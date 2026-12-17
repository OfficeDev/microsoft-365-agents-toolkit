const fs = require("node:fs");
const { parseDocument } = require("yaml");

const featureFlagPrefix = "feature_flag:";
const featureFlagPattern = /^([A-Z][A-Z0-9_]*)=(true|false)$/;

function readFeatureFlags(tags) {
  const flags = [];
  const names = new Set();
  for (const tag of tags) {
    if (typeof tag !== "string" || !tag.startsWith(featureFlagPrefix)) {
      continue;
    }

    const match = featureFlagPattern.exec(tag.slice(featureFlagPrefix.length));
    if (match === null || names.has(match[1])) {
      throw new Error(`Invalid plan feature flag tag: ${tag}`);
    }
    names.add(match[1]);
    flags.push({ name: match[1], value: match[2] });
  }
  return flags;
}

function prepareVscuseConfig(configText, planText) {
  const document = parseDocument(configText, { uniqueKeys: true });
  if (document.errors.length > 0) {
    throw new Error(`Invalid vscuse config: ${document.errors[0].message}`);
  }

  const planTags = JSON.parse(planText)?.plan_metadata?.tags;
  const tags = Array.isArray(planTags) ? planTags : [];
  for (const flag of readFeatureFlags(tags)) {
    document.setIn(["docker", "environment", flag.name], flag.value);
  }
  if (tags.includes("app_env:plain_openai")) {
    // Deleting this entry would let vscuse inject its own Azure endpoint instead.
    document.setIn(["docker", "environment", "AZURE_OPENAI_ENDPOINT"], "");
  }
  if (tags.includes("app_auth:foundry-cli-user")) {
    for (const name of [
      "AZURE_ACCOUNT_NAME",
      "AZURE_ACCOUNT_PASSWORD",
      "M365_TENANT_ID",
    ]) {
      document.setIn(["docker", "environment", name], "${" + name + "}");
    }
    for (const name of [
      "AZURE_OPENAI_API_KEY",
      "AZURE_OPENAI_ENDPOINT",
      "OPENAI_API_KEY",
      "OPENAI_BASE_URL",
    ]) {
      document.setIn(["docker", "environment", name], "");
    }
  }
  return document.toString();
}

function main(args) {
  if (args.length !== 3) {
    throw new Error(
      "Usage: node prepare-vscuse-config.cjs <config> <plan> <output>",
    );
  }
  const [configPath, planPath, outputPath] = args;
  const configText = fs.readFileSync(configPath, "utf8");
  const planText = fs.readFileSync(planPath, "utf8");
  fs.writeFileSync(
    outputPath,
    prepareVscuseConfig(configText, planText),
    "utf8",
  );
}

if (require.main === module) {
  main(process.argv.slice(2));
}

module.exports = { prepareVscuseConfig };
