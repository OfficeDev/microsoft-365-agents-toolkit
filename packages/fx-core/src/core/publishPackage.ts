// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { err, FxError, ok, Result, Tools, UserError } from "@microsoft/teamsfx-api";
import fs from "fs-extra";
import {
  getResourceServiceEndpoint,
  MosServiceScope,
  ResourceServiceType,
} from "../common/constants";
import { getLocalizedString } from "../common/localizeUtils";
import { AppScope, PackageService } from "../component/m365/packageService";
import { assembleError, FileNotFoundError, UserCancelError } from "../error";

/** Project-free package submission inputs for the engine. */
export interface PublishPackageInputs {
  packageFile: string;
  abortSignal?: AbortSignal;
}

/** Confirmed MOS submission identifiers, not administrator approval. */
export interface PublishPackageResult {
  titleId: string;
  appId: string;
}

const source = "FxCoreClient";

export async function publishPackage(
  tools: Tools,
  inputs: PublishPackageInputs
): Promise<Result<PublishPackageResult, FxError>> {
  const signal = inputs?.abortSignal;
  const cancelled = () => err<PublishPackageResult, FxError>(new UserCancelError(source));
  if (signal?.aborted) return cancelled();
  if (typeof inputs?.packageFile !== "string" || !inputs.packageFile.trim()) {
    return err(
      new UserError({
        source,
        name: "InvalidPackageFile",
        message: getLocalizedString("core.publishPackage.invalidPath"),
      })
    );
  }
  const packageFile = inputs.packageFile;
  try {
    const bytes = await fs.readFile(packageFile);
    if (signal?.aborted) return cancelled();
    const token = await tools.tokenProvider.m365TokenProvider.getAccessToken({
      scopes: MosServiceScope(),
    });
    if (token.isErr()) return err(token.error);
    if (signal?.aborted) return cancelled();
    const service = new PackageService(
      getResourceServiceEndpoint(ResourceServiceType.MOS3),
      tools.logProvider,
      tools.tokenProvider.m365TokenProvider
    );
    const [titleId, appId] = await service.publishAgent(token.value, packageFile, AppScope.Tenant, {
      signal,
      packageBytes: bytes,
    });
    if (signal?.aborted) return cancelled();
    return ok({ titleId, appId });
  } catch (error) {
    if (signal?.aborted) return cancelled();
    if (error instanceof Error && "code" in error && error.code === "ENOENT") {
      return err(new FileNotFoundError(source, packageFile));
    }
    return err(assembleError(error, source));
  }
}
