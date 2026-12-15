// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { spawnSync } from "child_process";
import { createHash } from "crypto";
import * as fs from "fs";
import * as path from "path";
import { describe, expect, it } from "vitest";
import { renderMustache } from "../../src/v4/runtime/renderMustache";
import baselines from "./fixtures/pythonLegacyBaselines.json";
import customApi from "./fixtures/pythonCustomApi.json";

const repo = path.resolve(__dirname, "../../../..");
const fixture = path.join(__dirname, "fixtures", "python_runtime.py");
const legacyDigests: Record<string, string> = baselines.digests;
const families = [
  "basic-custom-engine-agent",
  "custom-copilot-basic",
  "custom-copilot-rag-customize",
  "custom-copilot-rag-azure-ai-search",
  "custom-copilot-rag-custom-api",
];
const variants = ["legacy", "v4"].flatMap((channel) =>
  families.map((family) => ({ channel, family }))
);

function sourceRoot(channel: string, family: string): string {
  return channel === "v4"
    ? path.join(repo, "templates", "v4", "create", family, "content", "python")
    : path.join(
        repo,
        "templates",
        "vsc",
        "python",
        family === "custom-copilot-rag-custom-api" ? "teams-agent-with-data-custom-api-v2" : family
      );
}

function runtimeFiles(root: string, relative = ""): string[] {
  return fs.readdirSync(path.join(root, relative), { withFileTypes: true }).flatMap((entry) => {
    const name = path.join(relative, entry.name);
    if (entry.isDirectory()) {
      return entry.name === "__pycache__" ? [] : runtimeFiles(root, name);
    }
    return /(?:\.py(?:\.tpl)?|requirements\.txt(?:\.tpl)?|instructions\.txt|functions\.json)$/.test(
      name
    ) ||
      (name.startsWith(`src${path.sep}`) && name.endsWith(".md"))
      ? [name]
      : [];
  });
}

function render(
  channel: string,
  family: string,
  modern: boolean,
  provider: "azure" | "openai" = "azure"
): Map<string, string> {
  const root = sourceRoot(channel, family);
  const files = new Map<string, string>();
  for (const relative of runtimeFiles(root)) {
    const source = fs.readFileSync(path.join(root, relative), "utf8").replace(/\r\n/g, "\n");
    const result = relative.endsWith(".tpl")
      ? renderMustache(source, {
          useFoundryProject: modern,
          useAzureOpenAI: !modern && provider === "azure",
          useOpenAI: !modern && provider === "openai",
        })._unsafeUnwrap()
      : source;
    const output = relative.replace(/\.tpl$/, "");
    expect(files.has(output), `duplicate rendered output: ${output}`).toBe(false);
    files.set(output, result);
  }
  return files;
}

function digest(files: Map<string, string>): string {
  const portable = [...files]
    .map(([file, content]) => [file.split(path.sep).join("/"), content])
    .sort(([left], [right]) => left.localeCompare(right, "en"));
  return createHash("sha256").update(JSON.stringify(portable)).digest("hex");
}

function materialize(files: Map<string, string>, family: string): string {
  const root = fs.mkdtempSync(path.join(process.cwd(), ".foundry-python-"));
  for (const [file, original] of files) {
    let content = original;
    if (family === "custom-copilot-rag-custom-api") {
      // The API generator fills these slots after Mustache rendering. Use one fixed
      // generated operation, not a fake conversation/model implementation.
      content = content
        .replace("//Replace with functions to be imported", "get_company")
        .replace("// Replace with function definition code", customApi.registration)
        .replace("// Replace with function handler code", customApi.handler)
        .replace("{{OPENAPI_SPEC_PATH}}", "company.json");
      if (file === path.join("src", "functions.json") && !content.trim()) {
        content = JSON.stringify(customApi.functions);
      }
    }
    const destination = path.join(root, file);
    fs.mkdirSync(path.dirname(destination), { recursive: true });
    fs.writeFileSync(destination, content, "utf8");
  }
  if (family === "custom-copilot-rag-custom-api") {
    const directory = path.join(root, "src", "adaptiveCards");
    fs.mkdirSync(directory, { recursive: true });
    fs.writeFileSync(path.join(directory, "get_company.json"), JSON.stringify(customApi.card));
  }
  return root;
}

function python(
  channel: string,
  family: string,
  modern: boolean,
  scenario: string,
  target = "local"
): void {
  const root = materialize(render(channel, family, modern), family);
  try {
    const result = spawnSync(
      process.env.PYTHON_EXECUTABLE ?? "python",
      ["-B", fixture, root, family, scenario, target],
      {
        cwd: root,
        encoding: "utf8",
        timeout: 20000,
        env: { ...process.env, PYTHONDONTWRITEBYTECODE: "1", PYTHONUTF8: "1" },
      }
    );
    expect(
      result.error,
      "Python must be available; no SDK installation is required"
    ).toBeUndefined();
    expect(result.status, `${result.stdout}\n${result.stderr}`).toBe(0);
  } finally {
    fs.rmSync(root, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 });
  }
}

function requirements(files: Map<string, string>): Map<string, string> {
  const dependencies = new Map<string, string>();
  for (const [name, content] of files) {
    if (!name.endsWith("requirements.txt")) continue;
    for (const line of content.split("\n")) {
      const match = /^\s*([A-Za-z0-9][A-Za-z0-9._-]*)(?:\[[^\]]+\])?\s*([^#]*)/.exec(line);
      if (match) dependencies.set(match[1].toLowerCase().replace(/[._-]+/g, "-"), match[2].trim());
    }
  }
  return dependencies;
}

describe("Foundry Python generated runtime (offline SDK/channel boundaries)", () => {
  for (const { channel, family } of variants) {
    describe(`${channel}/${family}`, () => {
      it("FP-CREATE-01: flag-off runtime/dependencies match immutable pre-feature renders", () => {
        for (const provider of ["azure", "openai"] as const) {
          const key = `${channel}/${family}/${provider}`;
          expect(digest(render(channel, family, false, provider)), key).toBe(legacyDigests[key]);
        }
      });

      it("FP-CREATE-01: flag-off Python is executable syntax after API operation generation", () => {
        python(channel, family, false, "syntax");
      });

      it("FP-CREATE-05: modern source has valid syntax, project SDK dependencies and original channel SDK", () => {
        python(channel, family, true, "syntax");
        const files = render(channel, family, true);
        const deps = requirements(files);
        expect(deps.get("azure-ai-projects"), "Foundry SDK 2.x provides project Responses").toMatch(
          /(?:>=|~=|==)\s*[2-9]\d*\./
        );
        expect(deps.get("azure-identity"), "async Entra credentials").toMatch(/(?:>=|~=|==)\s*1\./);
        expect(deps.has("openai"), "AsyncOpenAI client returned by the project SDK").toBe(true);
        expect(deps.has("aiohttp"), "Azure async HTTP transport must be installable").toBe(true);
        expect(deps.has("microsoft-teams-ai")).toBe(false);
        expect(deps.has("microsoft-teams-openai")).toBe(false);
        expect(
          deps.has(
            family === "basic-custom-engine-agent"
              ? "microsoft-agents-hosting-aiohttp"
              : "microsoft-teams-apps"
          )
        ).toBe(true);
        const source = [...files]
          .filter(([name]) => name.endsWith(".py"))
          .map(([, content]) => content)
          .join("\n");
        expect(source).not.toMatch(/(?:from|import)\s+microsoft[._]teams\.(?:ai|openai)\b/);
        expect(source).not.toMatch(/\b(?:AZURE_OPENAI_API_KEY|OPENAI_API_KEY)\b/);
      });

      it("FP-DEBUG-03: Foundry uses only the async Azure CLI user locally despite competing credentials", () => {
        python(channel, family, true, "identity");
      });

      it("FP-CLOUD-06: Foundry uses only deployed managed identity despite local credentials", () => {
        python(channel, family, true, "identity", "cloud");
      });

      for (const target of ["local", "cloud"]) {
        it(`FP-DEBUG-05 / FP-CLOUD-07: ${target} permission recovery names the role and appropriate identity`, () => {
          python(channel, family, true, "denied", target);
        });
      }
    });
  }

  it("FP-CREATE-08: basic CEA awaits Responses and sends generated text through Agents SDK", () => {
    python("v4", "basic-custom-engine-agent", true, "conversation");
  });

  it("FP-CREATE-08: general agent preserves isolated conversation history, direct streaming, group replies and feedback", () => {
    python("v4", "custom-copilot-basic", true, "conversation");
  });

  it("FP-CREATE-08: custom data reaches inference and preserves structured citations and feedback", () => {
    python("v4", "custom-copilot-rag-customize", true, "retrieval");
  });

  it("FP-CREATE-08: search uses keyless async resource embeddings and preserves vector retrieval, citations and feedback", () => {
    python("v4", "custom-copilot-rag-azure-ai-search", true, "retrieval");
  });

  it("FP-CREATE-08: search indexing embeds real documents without a model key and uploads vectors", () => {
    python("v4", "custom-copilot-rag-azure-ai-search", true, "indexing");
  });

  it("FP-CREATE-08: custom API executes the requested local tool, returns its output and renders its card", () => {
    python("v4", "custom-copilot-rag-custom-api", true, "tool");
  });
});
