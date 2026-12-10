{{^useFoundryProject}}const { AzureKeyCredential, SearchClient, SearchIndexClient } = require("@azure/search-documents");
const { createIndexIfNotExists, delay, upsertDocuments, getEmbeddingVector } = require("./utils");
const path = require("path");
const fs = require("fs");

const searchApiKey = process.argv[2];
if (!searchApiKey) {
  throw new Error("Missing input Azure AI Search Key");
}
{{#useOpenAI}}
const openAIKey = process.argv[3];
if (!openAIKey) {
  throw new Error("Missing input OpenAI Key");
}
process.env.SECRET_OPENAI_API_KEY = openAIKey;
{{/useOpenAI}}
{{#useAzureOpenAI}}
const azureOpenAIKey = process.argv[3];
if (!azureOpenAIKey) {
  throw new Error("Missing input Azure OpenAI Key");
}
process.env.SECRET_AZURE_OPENAI_API_KEY = azureOpenAIKey;
{{/useAzureOpenAI}}

/**
 *  Main function that creates the index and upserts the documents.
 */
async function main() {
    const index = "my-documents";

    {{#useOpenAI}}
    if (!process.env.AZURE_SEARCH_ENDPOINT) {
    {{/useOpenAI}}
    {{#useAzureOpenAI}}
    if (
        !process.env.AZURE_SEARCH_ENDPOINT ||
        !process.env.AZURE_OPENAI_ENDPOINT ||
        !process.env.AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME
    ) {
    {{/useAzureOpenAI}}
        {{#useOpenAI}}
        throw new Error(
            "Missing environment variable - please check that AZURE_SEARCH_ENDPOINT is set."
        );
        {{/useOpenAI}}
        {{#useAzureOpenAI}}
        throw new Error(
            "Missing environment variables - please check that AZURE_SEARCH_ENDPOINT, AZURE_OPENAI_ENDPOINT and AZURE_OPENAI_EMBEDDING_DEPLOYMENT_NAME are set."
        );
        {{/useAzureOpenAI}}
    }

    const searchApiEndpoint = process.env.AZURE_SEARCH_ENDPOINT;
    const credentials = new AzureKeyCredential(searchApiKey);

    const searchIndexClient = new SearchIndexClient(searchApiEndpoint, credentials);
    createIndexIfNotExists(searchIndexClient, index);
    // Wait 5 seconds for the index to be created
    await delay(5000);

    const searchClient = new SearchClient(searchApiEndpoint, index, credentials);

    const filePath = path.join(__dirname, "./data");
    const files = fs.readdirSync(filePath);
    const data = [];
    for (let i=1;i<=files.length;i++) {
        const content = fs.readFileSync(path.join(filePath, files[i-1]), "utf-8");
        data.push({
            docId: i+"",
            docTitle: files[i-1],
            description: content,
            descriptionVector: await getEmbeddingVector(content),
        });
    }
    await upsertDocuments(searchClient, data);
}

main();

module.exports = main;
{{/useFoundryProject}}{{#useFoundryProject}}"use strict";
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.
Object.defineProperty(exports, "__esModule", { value: true });
exports.main = main;
const search_documents_1 = require("@azure/search-documents");
const utils_1 = require("./utils");
const path_1 = require("path");
const fs = require("fs");
const searchApiKey = process.argv[2];
if (!searchApiKey) {
  throw new Error("Missing input Azure AI Search Key");
}
/**
 *  Main function that creates the index and upserts the documents.
 */
async function main() {
  const index = "my-documents";
  if (!process.env.AZURE_SEARCH_ENDPOINT) {
    throw new Error("Missing AZURE_SEARCH_ENDPOINT.");
  }
  const searchApiEndpoint = process.env.AZURE_SEARCH_ENDPOINT;
  const credentials = new search_documents_1.AzureKeyCredential(searchApiKey);
  const searchIndexClient = new search_documents_1.SearchIndexClient(
    searchApiEndpoint,
    credentials,
  );
  await (0, utils_1.createIndexIfNotExists)(searchIndexClient, index);
  // Wait 5 seconds for the index to be created
  await (0, utils_1.delay)(5000);
  const searchClient = new search_documents_1.SearchClient(searchApiEndpoint, index, credentials);
  const filePath = path_1.default.join(__dirname, "./data");
  const files = fs.readdirSync(filePath);
  const data = [];
  for (let i = 1; i <= files.length; i++) {
    const content = fs.readFileSync(path_1.default.join(filePath, files[i - 1]), "utf-8");
    data.push({
      docId: i + "",
      docTitle: files[i - 1],
      description: content,
      descriptionVector: await (0, utils_1.getEmbeddingVector)(content),
    });
  }
  await (0, utils_1.upsertDocuments)(searchClient, data);
}
void main().catch(() => {
  console.error(
    "Indexing failed. Check Search configuration, Azure CLI login and Foundry embedding access.",
  );
  process.exitCode = 1;
});
{{/useFoundryProject}}