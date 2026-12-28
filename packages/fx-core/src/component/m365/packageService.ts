// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { hooks } from "@feathersjs/hooks";
import {
  err,
  FxError,
  LogProvider,
  M365TokenProvider,
  ok,
  Result,
  SystemError,
  TeamsAppManifest,
  UserError,
} from "@microsoft/teamsfx-api";
import AdmZip from "adm-zip";
import axios, { AxiosResponse } from "axios";
import FormData from "form-data";
import fs from "fs-extra";
import https from "https";
import { setTimeout as delay } from "node:timers/promises";
import stripBom from "strip-bom";
import {
  getResourceServiceEndpoint,
  MosServiceScope,
  ResourceServiceType,
} from "../../common/constants";
import { FeatureFlags, featureFlagManager } from "../../common/featureFlags";
import { ErrorContextMW, TOOLS } from "../../common/globalVars";
import { getDefaultString, getLocalizedString } from "../../common/localizeUtils";
import { TreatmentVariables } from "../../common/treatmentVariables";
import {
  Component,
  sendTelemetryErrorEvent,
  sendTelemetryEvent,
  TelemetryEvent,
  TelemetryProperty,
} from "../../common/telemetry";
import { waitSeconds } from "../../common/utils";
import { WrappedAxiosClient } from "../../common/wrappedAxiosClient";
import { assembleError, isUserCancelError, UserCancelError } from "../../error/common";
import { ErrorCategory } from "../../error/types";
import { AppUser } from "../driver/teamsApp/interfaces/appdefinitions/appUser";
import {
  createPolicyError,
  isPolicyObject,
  isStrongPolicyEtag,
  MosPolicyPublicationRequest,
  parsePolicyObject,
  PolicyDestinationResult,
  PreparedPolicyPublication,
  publishPolicyActionName,
  withMosPolicyHttpDiagnostic,
} from "../workiq/policyPublication";
import { advancedDASettingUrl, M365HelpLink } from "./constants";
import {
  NotExtendedToM365Error,
  PackageValidationFailedError,
  PackageValidationFailureReason,
} from "./errors";
import { M365AppDefinition, M365AppEntity } from "./interface";
import { prepareIncrementalSkillUpload } from "./skills/incrementalSkillUpload";
import { requestSkillOperation } from "./skills/skillRequest";

const M365ErrorSource = "M365";
const M365ErrorComponent = "PackageService";

// MOS/Titles API maximum upload size (10 MB)
const MOS_MAX_PACKAGE_SIZE_BYTES = 10 * 1024 * 1024;

interface MosPolicyEnvelope {
  policy: Record<string, unknown>;
}

function isMosPolicyEnvelope(value: unknown): value is MosPolicyEnvelope {
  return isPolicyObject(value) && Object.hasOwn(value, "policy") && isPolicyObject(value.policy);
}

function mosPolicyEtag(response: AxiosResponse<unknown>): string | undefined {
  const value: unknown = response.headers.etag ?? response.headers.ETag;
  return typeof value === "string" && isStrongPolicyEtag(value) ? value : undefined;
}

function mosPolicyAccessError(status: number): FxError | undefined {
  if (status === 401)
    return createPolicyError("POLICY_MOS_TOKEN_REJECTED", "driver.workiq.error.mosTokenRejected");
  if (status === 403)
    return createPolicyError("POLICY_MOS_ACCESS_DENIED", "driver.workiq.error.mosAccessDenied");
}

function mosPolicyHttpError(
  response: AxiosResponse<unknown>,
  error: FxError,
  token: string
): FxError {
  return withMosPolicyHttpDiagnostic(
    error,
    response.status,
    response.data,
    [
      response.headers["x-ms-request-id"],
      response.headers["request-id"],
      response.headers.traceresponse,
    ],
    token
  );
}

export enum AppScope {
  Personal = "Personal",
  Shared = "Shared",
  Tenant = "Tenant",
}

export interface PackageUploadOptions {
  signal?: AbortSignal;
  /**
   * An exact byte snapshot. Supplying it opts out of file rereads,
   * incremental skill rewriting, and upload retries after uncertain effects.
   */
  packageBytes?: Buffer;
}

export const AgentPermission = {
  name: "Agent",
  owner: "Owner",
  type: "M365",
};

enum BuilderValidationStatus {
  Pending = "pending",
  Successful = "successful",
  Failed = "failed",
}

interface BuilderPackageUploadResponse {
  statusId?: string;
}

interface BuilderPackageStatusResponse {
  titleId?: string;
  appId?: string;
  validationInfo?: {
    completedDate?: string;
    failureReasons?: PackageValidationFailureReason[];
    status: BuilderValidationStatus;
  };
}

// Call m365 service for package CRUD
export class PackageService {
  private static sharedInstance: PackageService;

  private readonly axiosInstance;
  private readonly initEndpoint;
  private readonly logger: LogProvider | undefined;

  public static GetSharedInstance(): PackageService {
    if (!PackageService.sharedInstance) {
      PackageService.sharedInstance = new PackageService(
        getResourceServiceEndpoint(ResourceServiceType.MOS3),
        TOOLS.logProvider
      );
    }
    return PackageService.sharedInstance;
  }

  public constructor(
    endpoint: string,
    logger?: LogProvider,
    private readonly m365TokenProvider?: M365TokenProvider
  ) {
    this.axiosInstance = WrappedAxiosClient.create({
      httpsAgent: new https.Agent({ keepAlive: true }),
    });
    this.initEndpoint = endpoint;
    this.logger = logger;
  }

  public async publishWorkIqPolicy(
    request: MosPolicyPublicationRequest
  ): Promise<PolicyDestinationResult> {
    const prepared = await this.prepareWorkIqPolicy(request);
    if (prepared.isErr())
      return err({
        state: "not-started",
        error: prepared.error,
      });
    return prepared.value.publish();
  }

  public async prepareWorkIqPolicy(
    input: MosPolicyPublicationRequest
  ): Promise<Result<PreparedPolicyPublication, FxError>> {
    const request = {
      ...input,
      policy: { ...input.policy, bytes: Buffer.from(input.policy.bytes) },
    };
    if (request.signal?.aborted) {
      return err(new UserCancelError(publishPolicyActionName));
    }
    const policy = parsePolicyObject(request.policy.bytes);
    if (policy.isErr()) return err(policy.error);
    // Preserve exact numeric values instead of reserializing the parsed JSON.
    const body = `{"policy":${stripBom(request.policy.bytes.toString("utf8"))}}`;
    const authenticationError = () =>
      createPolicyError("POLICY_AUTH_REQUIRED", "driver.workiq.error.authentication");
    let token: Result<string, FxError>;
    try {
      if (!this.m365TokenProvider) {
        return err(authenticationError());
      }
      token = await this.m365TokenProvider.getAccessToken({ scopes: MosServiceScope() });
    } catch (error) {
      return err(
        error instanceof Error && isUserCancelError(error)
          ? new UserCancelError(publishPolicyActionName)
          : authenticationError()
      );
    }
    if (token.isErr()) {
      return err(
        isUserCancelError(token.error)
          ? new UserCancelError(publishPolicyActionName)
          : authenticationError()
      );
    }
    if (!token.value.trim()) return err(authenticationError());
    if (request.signal?.aborted) {
      return err(new UserCancelError(publishPolicyActionName));
    }
    let serviceUrl: URL;
    try {
      serviceUrl = new URL(await this.getTitleServiceUrl(token.value, request.signal));
      if (
        serviceUrl.protocol !== "https:" ||
        serviceUrl.username ||
        serviceUrl.password ||
        serviceUrl.href.includes("?") ||
        serviceUrl.href.includes("#")
      ) {
        return err(
          createPolicyError("MosDiscoveryError", "driver.workiq.error.serviceDiscovery", "system")
        );
      }
    } catch (error) {
      return err(
        request.signal?.aborted || (error instanceof Error && isUserCancelError(error))
          ? new UserCancelError(publishPolicyActionName)
          : createPolicyError("MosDiscoveryError", "driver.workiq.error.serviceDiscovery", "system")
      );
    }
    if (request.signal?.aborted) {
      return err(new UserCancelError(publishPolicyActionName));
    }
    const accessToken = token.value;
    const version = await this.readWorkIqPolicyEtag(request, accessToken, serviceUrl);
    if (version.isErr()) return err(version.error);
    if (request.signal?.aborted) return err(new UserCancelError(publishPolicyActionName));
    const preparedRequest = { ...request, etag: version.value, body };
    return ok({
      publish: () => this.publishPreparedWorkIqPolicy(preparedRequest, accessToken, serviceUrl),
    });
  }

  private async readWorkIqPolicyEtag(
    request: MosPolicyPublicationRequest,
    token: string,
    serviceUrl: URL
  ): Promise<Result<string | undefined, FxError>> {
    const readError = () =>
      createPolicyError("POLICY_MOS_READ_FAILED", "driver.workiq.error.mosPolicyRead", "system");
    try {
      const response = await this.axiosInstance.get<unknown>(
        `/builder/v1/tenants/titles/${encodeURIComponent(request.titleId)}/policies/workiq`,
        {
          baseURL: serviceUrl.href,
          headers: {
            Authorization: `Bearer ${token}`,
            "Accept-Encoding": "identity",
          },
          signal: request.signal,
          timeout: 30000,
          maxRedirects: 0,
          validateStatus: () => true,
        }
      );
      if (response.status === 404) return ok(undefined);
      const etag = mosPolicyEtag(response);
      if (response.status === 200 && isMosPolicyEnvelope(response.data) && etag) return ok(etag);
      return err(
        mosPolicyHttpError(response, mosPolicyAccessError(response.status) ?? readError(), token)
      );
    } catch (error) {
      return err(
        request.signal?.aborted || (error instanceof Error && isUserCancelError(error))
          ? new UserCancelError(publishPolicyActionName)
          : readError()
      );
    }
  }

  private async publishPreparedWorkIqPolicy(
    request: MosPolicyPublicationRequest & {
      etag?: string;
      body: string;
    },
    token: string,
    serviceUrl: URL
  ): Promise<PolicyDestinationResult> {
    if (request.signal?.aborted) {
      return err({ state: "not-started", error: new UserCancelError(publishPolicyActionName) });
    }
    try {
      const response = await this.axiosInstance.put<unknown>(
        `/builder/v1/tenants/titles/${encodeURIComponent(request.titleId)}/policies/workiq`,
        request.body,
        {
          baseURL: serviceUrl.href,
          headers: {
            Authorization: `Bearer ${token}`,
            "Accept-Encoding": "identity",
            "Content-Type": "application/json",
            ...(request.etag ? { "If-Match": request.etag } : { "If-None-Match": "*" }),
          },
          signal: request.signal,
          timeout: 30000,
          maxRedirects: 0,
          validateStatus: () => true,
        }
      );
      if ([200, 201, 204].includes(response.status)) {
        const etag = mosPolicyEtag(response);
        const expectedStatus = request.etag === undefined ? 201 : 200;
        if (response.status !== expectedStatus || !isMosPolicyEnvelope(response.data) || !etag) {
          return err({
            state: "unknown",
            error: createPolicyError("MosAckError", "driver.workiq.error.outcomeUnknown", "system"),
          });
        }
        return ok({ state: "confirmed", etag });
      }
      if (response.status === 409 || response.status === 412) {
        return err({
          state: "conflict",
          error: mosPolicyHttpError(
            response,
            createPolicyError("WorkIqMosPolicyConflict", "driver.workiq.error.conflict"),
            token
          ),
        });
      }
      if ([400, 401, 403, 404, 413, 428].includes(response.status)) {
        return err({
          state: "failed",
          error: mosPolicyHttpError(
            response,
            mosPolicyAccessError(response.status) ??
              createPolicyError("MosPolicyRejected", "driver.workiq.error.rejected"),
            token
          ),
        });
      }
      return err({
        state: "unknown",
        error: mosPolicyHttpError(
          response,
          createPolicyError(
            "WorkIqMosOutcomeUnknown",
            "driver.workiq.error.outcomeUnknown",
            "system"
          ),
          token
        ),
      });
    } catch (error) {
      if (error instanceof Error && isUserCancelError(error)) {
        return err({ state: "unknown", error: new UserCancelError(publishPolicyActionName) });
      }
      // Axios errors retain authorization headers and response bodies; never attach them.
      const code =
        axios.isAxiosError(error) && error.code && /^[A-Z_]+$/.test(error.code)
          ? error.code
          : "REQUEST_INTERRUPTED";
      return err({
        state: "unknown",
        error: createPolicyError(
          "WorkIqMosOutcomeUnknown",
          "driver.workiq.error.outcomeUnknown",
          "system",
          new Error(code)
        ),
      });
    }
  }

  private async withNetworkRetry<T>(
    fn: () => Promise<T>,
    retries = 3,
    signal?: AbortSignal
  ): Promise<T> {
    for (let i = 0; i < retries; i++) {
      this.checkAbort(signal);
      try {
        return await fn();
      } catch (e: any) {
        // Only retry on network/TLS errors (no HTTP response means transport-level failure)
        if (signal?.aborted || e.response || i === retries - 1) {
          throw e;
        }
        const networkCodes = [
          "ECONNRESET",
          "ECONNABORTED",
          "ECONNREFUSED",
          "ETIMEDOUT",
          "ENOTFOUND",
          "EAI_AGAIN",
          "ERR_NETWORK",
          "ERR_CANCELED",
          "ERR_TLS_CERT_ALTNAME_INVALID",
        ];
        const code =
          typeof e.code === "string" && networkCodes.includes(e.code) ? e.code : "NETWORK_ERROR";
        this.logger?.warning(
          getLocalizedString("info.m365.packageService.networkRetry", code, i + 1, retries)
        );
        await this.wait(1, signal);
      }
    }
    throw new Error("Unexpected: retry loop exited");
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getTitleServiceUrl(token: string, signal?: AbortSignal): Promise<string> {
    const endpoint = this.initEndpoint;
    try {
      try {
        new URL(endpoint);
      } catch (_) {
        throw new Error("Invalid URL. Mis-configuration SIDELOADING_SERVICE_ENDPOINT.");
      }

      const envInfo = await this.withNetworkRetry(
        () =>
          this.axiosInstance.get("/config/v1/environment", {
            baseURL: endpoint,
            ...(signal ? { signal } : {}),
            headers: {
              Authorization: `Bearer ${token}`,
            },
          }),
        3,
        signal
      );
      this.checkAbort(signal);
      this.logger?.debug(getLocalizedString("info.m365.packageService.titleServiceResolved"));
      new URL(envInfo.data.titlesServiceUrl);
      return envInfo.data.titlesServiceUrl;
    } catch (error: any) {
      this.logger?.error(getLocalizedString("error.m365.packageService.discoveryFailed"));
      throw error;
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async sideLoadXmlManifest(token: string, manifestPath: string): Promise<[string, string]> {
    try {
      this.validatePackageSize(manifestPath);
      const data = await fs.readFile(manifestPath);
      const content = new FormData();
      content.append("package", data);
      content.append("culture", "en-us");
      const serviceUrl = await this.getTitleServiceUrl(token);
      const uploadResponse = await this.axiosInstance.post(
        "/dev/v1/users/packages/addins",
        content.getBuffer(),
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/xml",
          },
        }
      );
      if (uploadResponse.status === 200) {
        const titleId: string = uploadResponse.data.titleId;
        const appId: string = uploadResponse.data.appId;
        this.logger?.info(`TitleId: ${titleId}`);
        this.logger?.info(`AppId: ${appId}`);
        this.logger?.verbose("Sideloading done.");
        return [titleId, appId];
      } else if (uploadResponse.status === 202) {
        const statusId = uploadResponse.data.statusId;
        this.logger?.debug(`Acquiring package with statusId: ${statusId as string} ...`);
        do {
          const statusResponse = await this.axiosInstance.get(
            `/dev/v1/users/packages/status/${statusId as string}`,
            {
              baseURL: serviceUrl,
              headers: { Authorization: `Bearer ${token}` },
            }
          );
          const resCode = statusResponse.status;
          this.logger?.debug(`Package status: ${resCode} ...`);
          if (resCode === 200) {
            const titleId: string = statusResponse.data.titleId;
            const appId: string = statusResponse.data.appId;
            this.logger?.info(`TitleId: ${titleId}`);
            this.logger?.info(`AppId: ${appId}`);
            this.logger?.verbose("Sideloading done.");
            return [titleId, appId];
          } else {
            await waitSeconds(2);
          }
        } while (true);
      } else {
        throw new Error(`Unknown response code: ${uploadResponse.status}}`);
      }
    } catch (error: any) {
      // this.logger?.error("Sideloading failed.");
      if (error.response) {
        // this.logger?.error(JSON.stringify(error.response.data));
        error = this.traceError(error);
      } else {
        // this.logger?.error(error.message);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async sideLoading(
    token: string,
    packagePath: string,
    appScope = AppScope.Personal
  ): Promise<[string, string, string]> {
    this.validatePackageSize(packagePath);
    const manifest = this.getManifestFromZip(packagePath);
    if (!manifest) {
      throw new Error("Invalid app package zip. manifest.json is missing");
    }
    const res = await this.sideLoadingV2(token, packagePath, appScope);
    let shareLink = "";
    if (appScope.toLowerCase() === AppScope.Shared.toLowerCase()) {
      shareLink = await this.getShareLink(token, res[0]);
    }
    sendTelemetryEvent(Component.core, TelemetryEvent.MosSideloadEnd, {
      [TelemetryProperty.MosTitleId]: res[0],
      [TelemetryProperty.MosAppId]: res[1],
      [TelemetryProperty.MosTitleIdentifier]: res[0],
      [TelemetryProperty.MosAppIdentifier]: res[1],
    });
    return [res[0], res[1], shareLink];
  }

  // Side loading using Builder API
  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async sideLoadingV2(
    token: string,
    packagePath: string,
    appScope: AppScope,
    options?: PackageUploadOptions
  ): Promise<[string, string]> {
    const signal = options?.signal;
    try {
      this.checkAbort(signal);
      const exactPackage = options?.packageBytes !== undefined;
      if (!exactPackage) this.checkZip(packagePath);
      let data = options?.packageBytes ?? (await fs.readFile(packagePath));
      this.checkAbort(signal);
      if (exactPackage) this.validatePackageSize(packagePath, data.byteLength);
      const serviceUrl = await this.getTitleServiceUrl(token, signal);
      this.checkAbort(signal);
      let hasSkills = false;
      if (
        !exactPackage &&
        featureFlagManager.getBooleanValue(FeatureFlags.IncrementalSkillUpload)
      ) {
        this.validatePackageSize(packagePath, data.byteLength);
        const prepared = await prepareIncrementalSkillUpload(
          data,
          serviceUrl,
          token,
          this.m365TokenProvider,
          this.logger
        );
        if (prepared.isErr()) throw prepared.error;
        data = prepared.value.data;
        hasSkills = prepared.value.hasSkills;
      }
      this.checkAbort(signal);
      const content = new FormData();
      content.append("package", data);
      content.append("info", JSON.stringify({ builderName: "TeamsToolKit" }));
      this.logger?.debug(`"Uploading package with sideLoading V2 in ${appScope} scope ..."`);
      const uploadHeaders = content.getHeaders();
      uploadHeaders["Authorization"] = `Bearer ${token}`;
      const isRaiValidationEnabled = await this.isRaiValidationEnabled();
      this.checkAbort(signal);
      const upload = () =>
        this.axiosInstance.post<BuilderPackageUploadResponse>(
          "/builder/v1/users/packages",
          content,
          {
            baseURL: serviceUrl,
            headers: uploadHeaders,
            ...((hasSkills || exactPackage) && { maxRedirects: 0 }),
            ...(signal && { signal }),
            params: {
              scope: appScope,
              ...(isRaiValidationEnabled && { isRAIValidationAsync: true }),
            },
          }
        );
      const uploadResult = exactPackage
        ? ok(await upload())
        : hasSkills
          ? await requestSkillOperation(upload, "never")
          : ok(await this.withNetworkRetry(upload, 3, signal));
      if (uploadResult.isErr()) throw uploadResult.error;
      this.checkAbort(signal);
      const uploadResponse = uploadResult.value;

      const statusId = uploadResponse.data?.statusId;
      if (typeof statusId !== "string" || !statusId.trim()) {
        throw new Error("Missing statusId in package upload response.");
      }
      this.logger?.debug(`Acquiring package with statusId: ${statusId} ...`);

      do {
        this.checkAbort(signal);
        const statusResponse = await this.axiosInstance.get<BuilderPackageStatusResponse>(
          `/builder/v1/users/packages/status/${encodeURIComponent(statusId)}`,
          {
            baseURL: serviceUrl,
            headers: { Authorization: `Bearer ${token}` },
            ...(signal && { signal }),
            ...(isRaiValidationEnabled && { params: { isRAIValidationAsync: true } }),
          }
        );
        this.checkAbort(signal);
        const resCode = statusResponse.status;
        this.logger?.debug(`Package status: ${resCode} ...`);

        if (!isRaiValidationEnabled) {
          if (resCode === 200) {
            const titleId = statusResponse.data?.titleId;
            const appId = statusResponse.data?.appId;
            if (
              typeof titleId !== "string" ||
              !titleId.trim() ||
              typeof appId !== "string" ||
              !appId.trim()
            ) {
              throw new Error("Missing titleId or appId in successful package status response.");
            }
            this.logger?.info(`TitleId: ${titleId}`);
            this.logger?.info(`AppId: ${appId}`);
            this.logger?.verbose("Sideloading done.");
            return [titleId, appId];
          }
          await this.wait(7, signal);
          continue;
        }

        const statusResult = statusResponse.data;
        const validationInfo = statusResult?.validationInfo;
        if (
          !validationInfo ||
          (validationInfo.status === BuilderValidationStatus.Pending &&
            (resCode === 202 || resCode === 200))
        ) {
          this.logger?.info(getLocalizedString("info.m365.packageService.raiValidationInProgress"));
          await this.wait(7, signal);
          continue;
        }

        if (resCode === 200 && validationInfo?.status === BuilderValidationStatus.Successful) {
          const { titleId, appId } = statusResult;
          if (
            typeof titleId !== "string" ||
            !titleId.trim() ||
            typeof appId !== "string" ||
            !appId.trim()
          ) {
            throw new Error("Missing titleId or appId in successful package status response.");
          }
          this.logger?.info(`TitleId: ${titleId}`);
          this.logger?.info(`AppId: ${appId}`);
          this.logger?.verbose("Sideloading done.");
          return [titleId, appId];
        }

        if (resCode === 200 && validationInfo?.status === BuilderValidationStatus.Failed) {
          const validationError = new PackageValidationFailedError(
            M365ErrorSource,
            validationInfo.failureReasons ?? []
          );
          this.logger?.error(validationError.displayMessage ?? validationError.message);
          throw validationError;
        }

        throw new Error(
          `Unexpected package status response: HTTP ${resCode}, validation status ${validationInfo?.status}.`
        );
      } while (true);
    } catch (error: any) {
      if (signal?.aborted) throw new UserCancelError(M365ErrorSource);
      if (error.response) {
        error = this.traceError(error);
      }
      const err = assembleError(error, M365ErrorSource);
      if (err instanceof UserError) {
        err.helpLink = M365HelpLink;
      }
      throw err;
    }
  }

  /**
   * Publish agent using Builder API (sideLoadingV2) and get share link for shared scope.
   * Returns [titleId, appId, shareLink]
   */
  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async publishAgent(
    token: string,
    packagePath: string,
    appScope: AppScope = AppScope.Personal,
    options?: PackageUploadOptions
  ): Promise<[string, string, string]> {
    this.checkAbort(options?.signal);
    const res = options
      ? await this.sideLoadingV2(token, packagePath, appScope, options)
      : await this.sideLoadingV2(token, packagePath, appScope);
    this.checkAbort(options?.signal);
    let shareLink = "";
    if (appScope.toLowerCase() === AppScope.Shared.toLowerCase()) {
      shareLink = await this.getShareLink(token, res[0]);
    }
    sendTelemetryEvent(Component.core, TelemetryEvent.MosSideloadEnd, {
      [TelemetryProperty.MosTitleId]: res[0],
      [TelemetryProperty.MosAppId]: res[1],
      [TelemetryProperty.MosTitleIdentifier]: res[0],
      [TelemetryProperty.MosAppIdentifier]: res[1],
    });
    return [res[0], res[1], shareLink];
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getShareLink(token: string, titleId: string): Promise<string> {
    const serviceUrl = await this.getTitleServiceUrl(token);
    try {
      const resp = await this.axiosInstance.get(
        `/marketplace/v1/users/titles/${titleId}/sharingInfo`,
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
        }
      );
      return resp.data.unifiedStoreLink;
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getLaunchInfoByManifestId(
    token: string,
    manifestId: string,
    signal?: AbortSignal
  ): Promise<any> {
    try {
      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.verbose(`Getting LaunchInfo with ManifestId ${manifestId} ...`);
      const launchInfo = await this.axiosInstance.post(
        "/catalog/v1/users/titles/launchInfo",
        {
          Id: manifestId,
          IdType: "ManifestId",
          Filter: {
            SupportedElementTypes: [
              // "Extensions", // Extensions require ClientDetails to be determined later
              "OfficeAddIns",
              "ExchangeAddIns",
              "FirstPartyPages",
              "Dynamics",
              "AAD",
              "LineOfBusiness",
              "StaticTabs",
              "ComposeExtensions",
              "Bots",
              "GraphConnector",
              "ConfigurableTabs",
              "Activities",
              "MeetingExtensionDefinition",
              "OpenAIPlugins",
              "Gpts",
              "DeclarativeCopilots",
              "Plugins",
            ],
          },
        },
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
          signal,
        }
      );

      this.logger?.debug(JSON.stringify(launchInfo.data));
      return launchInfo.data;
    } catch (error: any) {
      this.logger?.error("Get LaunchInfo failed.");
      if (error.response) {
        if (error.response.status === 404) {
          throw new NotExtendedToM365Error(M365ErrorSource);
        }
        error = this.traceError(error);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async retrieveTitleId(
    token: string,
    manifestId: string,
    signal?: AbortSignal
  ): Promise<string> {
    const launchInfo = await this.getLaunchInfoByManifestId(token, manifestId, signal);
    const titleId =
      (launchInfo.acquisition?.titleId?.id as string) ??
      (launchInfo.acquisition?.titleId as string);
    this.logger?.debug(`TitleId: ${titleId}`);
    return titleId;
  }

  public async retrieveAppId(token: string, manifestId: string): Promise<string | undefined> {
    const launchInfo = await this.getLaunchInfoByManifestId(token, manifestId);
    const appId = launchInfo.acquisition?.appId;
    this.logger?.debug(`AppId: ${appId as string}`);
    return appId;
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async unacquire(token: string, titleId: string, signal?: AbortSignal): Promise<void> {
    try {
      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.verbose(`Unacquiring package with TitleId ${titleId} ...`);
      await this.axiosInstance.delete(`/catalog/v1/users/acquisitions/${titleId}`, {
        baseURL: serviceUrl,
        headers: {
          Authorization: `Bearer ${token}`,
        },
        signal,
      });

      try {
        await this.axiosInstance.delete(`/builder/v1/users/titles/${titleId}`, {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
          signal,
        });
      } catch (error: any) {
        if (error.response && error.response.status === 404) {
          this.logger?.debug(`TitleId ${titleId} not found, skip deleting.`);
        } else {
          throw error;
        }
      }
      this.logger?.verbose("Unacquiring done.");
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getLaunchInfoByTitleId(
    token: string,
    titleId: string,
    signal?: AbortSignal
  ): Promise<unknown> {
    try {
      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.verbose(`Getting LaunchInfo with TitleId ${titleId} ...`);
      const launchInfo = await this.axiosInstance.get(
        `/catalog/v1/users/titles/${titleId}/launchInfo`,
        {
          baseURL: serviceUrl,
          params: {
            SupportedElementTypes:
              // eslint-disable-next-line no-secrets/no-secrets
              "Extensions,OfficeAddIns,ExchangeAddIns,FirstPartyPages,Dynamics,AAD,LineOfBusiness,StaticTabs,ComposeExtensions,Bots,GraphConnector,ConfigurableTabs,Activities,MeetingExtensionDefinition,OpenAIPlugins,Gpts,DeclarativeCopilots,Plugins",
          },
          headers: {
            Authorization: `Bearer ${token}`,
          },
          signal,
        }
      );
      this.logger?.info(JSON.stringify(launchInfo.data));
      return launchInfo.data;
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getActiveExperiences(
    token: string,
    ensureUpToDate = false
  ): Promise<string[] | undefined> {
    try {
      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.debug(`Get active experiences from service URL ${serviceUrl} ...`);
      // users/experiences is deprecating, using users/uitypes instead
      let response = await this.axiosInstance.get("/catalog/v1/users/uitypes", {
        baseURL: serviceUrl,
        headers: {
          Authorization: `Bearer ${token}`,
        },
      });
      let status = response.status;
      let activeExperiences = response.data?.activeExperiences as string[];
      const nextInterval = (response.data?.nextInterval as number) ?? -1;
      this.logger?.debug(`(${status}) Active experiences: ${JSON.stringify(activeExperiences)}`);

      // Short nextInterval means cache is refreshing
      if (ensureUpToDate && nextInterval > 0 && nextInterval < 10) {
        this.logger?.debug(`Active experiences is refreshing, wait for ${nextInterval} seconds.`);
        await waitSeconds(nextInterval);
        response = await this.axiosInstance.get("/catalog/v1/users/uitypes", {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
        });
        status = response.status;
        activeExperiences = response.data?.activeExperiences as string[];
        this.logger?.debug(`(${status}) Active experiences: ${JSON.stringify(activeExperiences)}`);
      }

      return activeExperiences;
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      throw assembleError(error, M365ErrorSource);
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async removePermission(
    token: string,
    titleId: string,
    user: AppUser
  ): Promise<Result<undefined, FxError>> {
    try {
      const appRes = await this.previewApp(token, titleId);
      if (appRes.isErr()) {
        return err(appRes.error);
      }
      const owners = appRes.value.owners;
      if (!this.isExistingUser(owners, user)) {
        return ok(undefined);
      }
      const newOwners = owners.filter((owner) => owner.entityId !== user.aadId);
      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.verbose(`Removing permission to user ${user.displayName} ...`);
      await this.axiosInstance.put(
        `/builder/v1/users/titles/${titleId}/owners?idType=TitleId`,
        {
          Owners: newOwners,
        },
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
        }
      );
      return ok(undefined);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async addOwner(
    token: string,
    titleId: string,
    user: AppUser
  ): Promise<Result<undefined, FxError>> {
    try {
      const appRes = await this.previewApp(token, titleId);
      if (appRes.isErr()) {
        return err(appRes.error);
      }
      const owners = appRes.value.owners;
      if (this.isExistingUser(owners, user)) {
        return ok(undefined);
      }
      const newOwners = owners.map((owner) => {
        return {
          EntityId: owner.entityId,
          EntityType: "User",
        };
      });
      newOwners.push({
        EntityId: user.aadId,
        EntityType: "User",
      });

      const serviceUrl = await this.getTitleServiceUrl(token);
      this.logger?.verbose(`Granting permission to user ${user.displayName} ...`);
      await this.axiosInstance.put(
        `/builder/v1/users/titles/${titleId}/owners?idType=TitleId`,
        {
          Owners: newOwners,
        },
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
        }
      );
      return ok(undefined);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async shareWithTenant(
    token: string,
    titleId: string
  ): Promise<Result<undefined, FxError>> {
    try {
      this.logger?.verbose(`Change shared scope of agent to tenant with titleId: ${titleId} ...`);
      const serviceUrl = await this.getTitleServiceUrl(token);
      await this.axiosInstance.post(
        `/builder/v1/users/titles/${titleId}/allowed?idType=TitleId`,
        {
          EntityCollection: {
            ForAllUsers: true,
            Entities: [],
          },
        },
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
        }
      );
      return ok(undefined);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async getSharedUsers(
    token: string,
    titleId: string
  ): Promise<Result<M365AppEntity[], FxError>> {
    try {
      this.logger?.verbose(`Getting shared users with titleId: ${titleId} ...`);
      const serviceUrl = await this.getTitleServiceUrl(token);
      const response = await this.axiosInstance.get(
        `/builder/v1/users/titles/${titleId}/allowed?idType=TitleId`,
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
        }
      );
      const entityCollection = response.data.entityCollection;
      if (entityCollection.entities === undefined) {
        return ok([]);
      }
      return ok(entityCollection.entities as M365AppEntity[]);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  // This will overwrite existing entity list
  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async shareWithUsers(
    token: string,
    entities: M365AppEntity[],
    titleId: string,
    appId?: string
  ): Promise<Result<undefined, FxError>> {
    try {
      this.logger?.verbose(`Adding shared users to app with titleId: ${titleId} ...`);
      const serviceUrl = await this.getTitleServiceUrl(token);
      await this.axiosInstance.post(
        `/builder/v1/users/titles/${appId ?? titleId}/allowed?idType=${
          appId ? "AppId" : "TitleId"
        }`,
        {
          EntityCollection: {
            ForAllUsers: false,
            Entities: entities,
          },
        },
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
        }
      );
      return ok(undefined);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async unshare(token: string, titleId: string): Promise<Result<undefined, FxError>> {
    try {
      this.logger?.verbose(`Removing shared users from app with titleId: ${titleId} ...`);
      const serviceUrl = await this.getTitleServiceUrl(token);
      await this.axiosInstance.delete(
        `/builder/v1/users/titles/${titleId}/allowed?idType=TitleId`,
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
            "Content-Type": "application/json",
          },
        }
      );
      return ok(undefined);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  @hooks([ErrorContextMW({ source: M365ErrorSource, component: M365ErrorComponent })])
  public async previewApp(
    token: string,
    titleId: string
  ): Promise<Result<M365AppDefinition, FxError>> {
    try {
      const serviceUrl = await this.getTitleServiceUrl(token);
      const response = await this.axiosInstance.get(
        `/marketplace/v1/users/titles/${titleId}/preview?idType=TitleId`,
        {
          baseURL: serviceUrl,
          headers: {
            Authorization: `Bearer ${token}`,
          },
        }
      );
      return ok(response.data);
    } catch (error: any) {
      if (error.response) {
        error = this.traceError(error);
      }
      return err(assembleError(error, M365ErrorSource));
    }
  }

  public async getCopilotStatus(
    token: string,
    ensureUpToDate = false
  ): Promise<boolean | undefined> {
    try {
      const activeExperiences = await this.getActiveExperiences(token, ensureUpToDate);
      const copilotAllowed =
        activeExperiences == undefined ? undefined : activeExperiences.includes("CopilotTeams");
      sendTelemetryEvent(Component.core, TelemetryEvent.CheckCopilot, {
        [TelemetryProperty.IsCopilotAllowed]: copilotAllowed?.toString() ?? "undefined",
      });
      return copilotAllowed;
    } catch (error: any) {
      sendTelemetryErrorEvent(
        Component.core,
        TelemetryEvent.CheckCopilot,
        new SystemError({
          error,
          source: M365ErrorSource,
          message: error.message ?? "Failed to get copilot status.",
          categories: [ErrorCategory.External],
        }),
        {
          [TelemetryProperty.CheckCopilotTracingId]: `${
            error.response?.headers?.traceresponse ??
            error.innerError?.response?.headers?.traceresponse ??
            ""
          }`,
        }
      );
      return undefined;
    }
  }

  private isExistingUser(owners: M365AppEntity[], user: AppUser): boolean {
    if (owners.length === 0) {
      return false;
    }
    // check entityid and aad id
    for (const owner of owners) {
      if (owner.entityId === user.aadId) {
        return true;
      }
    }
    return false;
  }

  private traceError(error: any): any {
    // add error details and trace to message
    const tracingId = (error.response.headers?.traceresponse ?? "") as string;
    const originalMessage = error.message as string;
    const innerError = error.response.data?.error ||
      error.response.data?.Error || { code: "", message: "" };
    const innerCode = innerError.Code ?? innerError.code ?? "";
    const innerMessage = innerError.Message ?? innerError.message ?? "";
    const finalMessage = `${originalMessage} (tracingId: ${tracingId}) ${innerCode}: ${innerMessage} `;

    error.message = finalMessage;

    // HTTP 400 as user error due to invalid input
    if (error.response?.status === 400) {
      error = new UserError({
        name: "PackageServiceError",
        error,
        source: M365ErrorSource,
        message: finalMessage,
      });
    } else if (
      error.response.status === 403 &&
      innerMessage === "User does not have access to upload advanced Copilot apps."
    ) {
      error = new UserError({
        name: "PackageServiceError",
        error,
        source: M365ErrorSource,
        message: getDefaultString(
          "error.m365.AdvancedPackageUploadsDisabled",
          advancedDASettingUrl
        ),
        displayMessage: getLocalizedString(
          "error.m365.AdvancedPackageUploadsDisabled",
          advancedDASettingUrl
        ),
      });
    }

    return error;
  }

  private checkZip(path: string) {
    try {
      const zip = new AdmZip(path, {});
      zip.getEntries();
    } catch (error: any) {
      this.logger?.debug(`Invalid input zip ${path}. ${error.message as string}`);
      this.logger?.warning(`Please make sure input path is a valid app package zip. ${path}`);
    }
  }

  private validatePackageSize(packagePath: string, bytes?: number) {
    const size = bytes ?? fs.statSync(packagePath).size;
    if (size > MOS_MAX_PACKAGE_SIZE_BYTES) {
      const actualMB = (size / (1024 * 1024)).toFixed(2);
      const maxMB = (MOS_MAX_PACKAGE_SIZE_BYTES / (1024 * 1024)).toFixed(2);
      throw new UserError({
        source: M365ErrorSource,
        name: "AppPackageSizeExceeded",
        message: getDefaultString("error.m365.packageService.packageSizeExceeded", actualMB, maxMB),
        displayMessage: getLocalizedString(
          "error.m365.packageService.packageSizeExceeded",
          actualMB,
          maxMB
        ),
      });
    }
  }

  private async isRaiValidationEnabled(): Promise<boolean> {
    const forceRaiValidationEnabled = process.env.TEAMSFX_RAI_VALIDATION_ENABLED;
    return forceRaiValidationEnabled === undefined
      ? ((await TOOLS.expServiceProvider?.getTreatmentVariableAsync<boolean>(
          TreatmentVariables.VSCodeConfig,
          TreatmentVariables.RaiValidation,
          true
        )) ?? false)
      : forceRaiValidationEnabled === "true" || forceRaiValidationEnabled === "1";
  }

  private checkAbort(signal?: AbortSignal): void {
    if (signal?.aborted) throw new UserCancelError(M365ErrorSource);
  }

  private async wait(seconds: number, signal?: AbortSignal): Promise<void> {
    this.checkAbort(signal);
    if (signal) await delay(seconds * 1000, undefined, { signal });
    else await waitSeconds(seconds);
    this.checkAbort(signal);
  }

  private getManifestFromZip(path: string): TeamsAppManifest | undefined {
    const zip = new AdmZip(path);
    const manifestEntry = zip.getEntry("manifest.json");
    if (!manifestEntry) {
      return undefined;
    }
    let manifestContent = manifestEntry.getData().toString("utf8");
    manifestContent = stripBom(manifestContent);
    return JSON.parse(manifestContent) as TeamsAppManifest;
  }
}
