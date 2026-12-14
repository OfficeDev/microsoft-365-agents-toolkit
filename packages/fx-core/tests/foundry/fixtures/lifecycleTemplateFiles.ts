// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { createHash } from "crypto";
import fs from "fs";
import path from "path";
import { renderTemplateFileData } from "../../../src/component/generator/utils";
import { renderMustache } from "../../../src/v4/runtime/renderMustache";

export const lifecycleRoots = (
  [
    ["basic-custom-engine-agent", ["ts", "js", "python"]],
    ["weather-agent", ["ts", "js"]],
    ["custom-copilot-basic", ["ts", "js", "python"]],
    ["custom-copilot-rag-customize", ["ts", "js", "python"]],
    ["custom-copilot-rag-azure-ai-search", ["ts", "js", "python"]],
    ["custom-copilot-rag-custom-api", ["ts", "js", "python"]],
    ["teams-collaborator-agent", ["ts"]],
  ] satisfies Array<[string, string[]]>
).flatMap(([family, languages]) =>
  languages.flatMap((language) =>
    ["legacy", "v4"].map((channel) => {
      const actual =
        family === "custom-copilot-rag-custom-api" && language === "python"
          ? "teams-agent-with-data-custom-api-v2"
          : family;
      const fullLanguage =
        language === "ts" ? "typescript" : language === "js" ? "javascript" : "python";
      return {
        key: `${channel}:${family}:${language}`,
        channel,
        relative:
          channel === "legacy"
            ? `templates/vsc/${language}/${actual}`
            : `templates/v4/create/${family}/content/${fullLanguage}`,
      };
    })
  )
);

export const lifecycleRepoRoot = path.resolve(__dirname, "../../../../..");

export function isLifecycleAsset(name: string): boolean {
  return /^(env\/|infra\/|\.gitignore|\.localConfigs|(?:m365agents|teamsapp).*\.yml)/.test(name);
}

export function lifecycleDigest(
  entries: Array<[string, Buffer]>,
  channel: string,
  provider: string
): string {
  const variables = {
    appName: "BaselineAgent",
    SafeProjectNameLowerCase: "baselineagent",
    useFoundryProject: "",
    useOpenAI: provider === "openai" ? "true" : "",
    useAzureOpenAI: provider === "azure" ? "true" : "",
    pathDelimiter: ";",
    NewDeveloperPortalApis: "",
    SandBoxedTeam: "",
  };
  const rendered = entries
    .filter(([name]) => !name.endsWith("foundry-access.bicep"))
    .map(([name, bytes]) => {
      const outputName = name.replace(/\.tpl$/, "");
      const rendered = (
        name.endsWith(".tpl")
          ? channel === "legacy"
            ? renderTemplateFileData(name, bytes, variables).toString()
            : renderMustache(bytes.toString("utf8"), variables)._unsafeUnwrap()
          : bytes.toString("utf8")
      ).replace(/\r\n/g, "\n");
      return [outputName, /\.ya?ml$/.test(outputName) ? rendered.replace(/\n?$/, "\n") : rendered];
    })
    .sort(([left], [right]) => left.localeCompare(right, "en"));
  return createHash("sha256").update(JSON.stringify(rendered)).digest("hex");
}

export function currentLifecycleEntries(relativeRoot: string): Array<[string, Buffer]> {
  const directory = path.join(lifecycleRepoRoot, relativeRoot);
  const entries: Array<[string, Buffer]> = [];
  function walk(current: string): void {
    for (const entry of fs.readdirSync(current, { withFileTypes: true })) {
      const file = path.join(current, entry.name);
      if (entry.isDirectory()) walk(file);
      else {
        const relative = path.relative(directory, file).replace(/\\/g, "/");
        if (isLifecycleAsset(relative)) entries.push([relative, fs.readFileSync(file)]);
      }
    }
  }
  walk(directory);
  return entries;
}
