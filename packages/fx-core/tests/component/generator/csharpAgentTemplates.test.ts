// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { parse } from "comment-json";
import { readFileSync } from "fs";
import { resolve } from "path";
import { satisfies } from "semver";
import { describe, expect, it } from "vitest";
import { parseStringPromise } from "xml2js";
import { renderTemplateFileData } from "../../../src/component/generator/utils";

const weather = "custom-copilot-weather-agent";

describe.each(["foundry-proxy-agent", "custom-copilot-travel-agent", weather])(
  "C# agent authentication: %s",
  (template) => {
    function render(file: string): string {
      const source = resolve(__dirname, "../../../../../templates/vs/csharp", template, file);
      return renderTemplateFileData(source, readFileSync(source), {
        ProjectName: "TestAgent",
        SafeProjectName: "TestAgent",
        TargetFramework: "net8.0",
        useOpenAI: true,
      }).toString();
    }

    it("AC-01: emits an authorization requirement for the messages endpoint", () => {
      const program = render("Program.cs.tpl");
      const route = program.split('app.MapPost("/api/messages"')[1]?.split("app.Map")[0];
      expect(route).toContain(".RequireAuthorization()");
      expect(route).not.toMatch(/IsDevelopment\(\).*RequireAuthorization/s);
    });

    it("AC-02: requires an Agents SDK with authentication enabled by default", async () => {
      const project = await parseStringPromise(render("{{ProjectName}}.csproj.tpl"));
      const groups: { PackageReference?: { $: { Include: string; Version: string } }[] }[] =
        project.Project.ItemGroup;
      const packages = groups.flatMap((group) => group.PackageReference ?? []);
      for (const name of [
        "Microsoft.Agents.Hosting.AspNetCore",
        "Microsoft.Agents.Authentication.Msal",
      ]) {
        const version = packages.find((item) => item.$.Include === name)?.$.Version;
        expect(version, name).toBeDefined();
        expect(satisfies(version ?? "", ">=1.10.90"), `${name} ${version}`).toBe(true);
      }
    });

    it("AC-03: limits anonymous access to the Weather Playground launch profile", () => {
      const settings = parse(render("Properties/launchSettings.json.tpl"));
      expect(settings).not.toHaveProperty([
        "profiles",
        "Start Project",
        "environmentVariables",
        "AGENTSSDK_ALLOW_ANONYMOUS",
      ]);
      if (template === weather) {
        expect(settings).toHaveProperty(
          "profiles.Microsoft 365 Agents Playground.environmentVariables",
          expect.objectContaining({
            ASPNETCORE_ENVIRONMENT: "Playground",
            AGENTSSDK_ALLOW_ANONYMOUS: "true",
          })
        );
      }
    });
  }
);
