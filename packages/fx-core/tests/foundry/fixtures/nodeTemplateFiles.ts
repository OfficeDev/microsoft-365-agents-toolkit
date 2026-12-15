// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { createHash } from "crypto";
import { readdirSync, readFileSync } from "fs";
import * as path from "path";
import * as ts from "typescript";
import { renderTemplateFileData } from "../../../src/component/generator/utils";
import { renderMustache } from "../../../src/v4/runtime/renderMustache";

export const families = [
  "basic-custom-engine-agent",
  "weather-agent",
  "custom-copilot-basic",
  "custom-copilot-rag-customize",
  "custom-copilot-rag-azure-ai-search",
  "custom-copilot-rag-custom-api",
  "teams-collaborator-agent",
];

export interface NodeVariant {
  channel: string;
  family: string;
  language: string;
  extension: string;
  key: string;
}

export const variants: NodeVariant[] = families.flatMap((family) =>
  (family === "teams-collaborator-agent" ? ["ts"] : ["js", "ts"]).flatMap((extension) =>
    ["legacy", "v4"].map((channel) => ({
      channel,
      family,
      extension,
      language: extension === "ts" ? "typescript" : "javascript",
      key: `${channel}:${family}:${extension}`,
    }))
  )
);

const repo = path.resolve(__dirname, "..", "..", "..", "..", "..");

export function renderNode(
  variant: NodeVariant,
  modern: boolean,
  provider = "azure"
): Map<string, string> {
  const root =
    variant.channel === "legacy"
      ? path.join(repo, "templates", "vsc", variant.extension, variant.family)
      : path.join(repo, "templates", "v4", "create", variant.family, "content", variant.language);
  const variables = {
    SafeProjectNameLowerCase: "foundryruntime",
    ProjectName: "Foundry Runtime",
    foundryProjectEndpoint: modern
      ? "https://runtime.services.ai.azure.com/api/projects/runtime"
      : "",
    foundryModelDeploymentName: modern ? "runtime-chat" : "",
    foundryEmbeddingDeploymentName: modern ? "runtime-embedding" : "",
    useFoundryProject: modern,
    useAzureOpenAI: !modern && provider === "azure",
    useOpenAI: !modern && provider === "openai",
  };
  const files = new Map<string, string>();
  const visit = (directory: string) => {
    for (const entry of readdirSync(directory, { withFileTypes: true })) {
      const file = path.join(directory, entry.name);
      if (entry.isDirectory()) {
        visit(file);
      } else {
        const relative = path.relative(root, file);
        // Only application runtime/dependencies: lifecycle, infrastructure and UX belong elsewhere.
        if (
          !relative.startsWith(`src${path.sep}`) &&
          !["package.json.tpl", "tsconfig.json", "tsup.config.js"].includes(relative)
        ) {
          continue;
        }
        const bytes = readFileSync(file);
        let content = bytes.toString("utf8");
        if (relative.endsWith(".tpl")) {
          content =
            variant.channel === "legacy"
              ? renderTemplateFileData(relative, bytes, variables).toString()
              : renderMustache(content, {
                  ...variables,
                  useFoundryProject: modern ? "true" : "",
                  useAzureOpenAI: !modern && provider === "azure" ? "true" : "",
                  useOpenAI: !modern && provider === "openai" ? "true" : "",
                })._unsafeUnwrap();
        }
        files.set(relative.replace(/\.tpl$/, ""), content.replace(/\r\n/g, "\n"));
      }
    }
  };
  visit(root);
  return files;
}

export function digests(files: Map<string, string>): Record<string, string> {
  return Object.fromEntries(
    [...files]
      .sort(([a], [b]) => a.localeCompare(b, "en"))
      .map(([name, content]) => [
        name.replace(/\\/g, "/"),
        createHash("sha256").update(content).digest("hex"),
      ])
  );
}

export function syntaxErrors(files: Map<string, string>): string[] {
  return [...files].flatMap(([name, source]) => {
    if (!/\.[cm]?[jt]s$/.test(name)) {
      return [];
    }
    const result = ts.transpileModule(source, {
      fileName: name,
      reportDiagnostics: true,
      compilerOptions: {
        target: ts.ScriptTarget.ES2022,
        module: ts.ModuleKind.CommonJS,
        esModuleInterop: true,
        allowJs: true,
      },
    });
    return (result.diagnostics ?? [])
      .filter((diagnostic) => diagnostic.category === ts.DiagnosticCategory.Error)
      .map(
        (diagnostic) => `${name}: ${ts.flattenDiagnosticMessageText(diagnostic.messageText, "\n")}`
      );
  });
}
