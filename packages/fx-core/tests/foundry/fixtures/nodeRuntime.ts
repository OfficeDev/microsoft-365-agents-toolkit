// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import * as path from "path";
import * as ts from "typescript";
import { runInNewContext } from "vm";
import { expect, vi } from "vitest";
import customApiFunctions from "./customApiFunctions.json";
import { NodeVariant, renderNode } from "./nodeTemplateFiles";

export const projectEndpoint = "https://runtime.services.ai.azure.com/api/projects/runtime";
export const modelDeployment = "runtime-chat";
export const embeddingDeployment = "runtime-embedding";

// These are external protocol fixtures, not a replacement prompt/conversation implementation.
// Public call shape: @azure/ai-projects 2.x AIProjectClient.getOpenAIClient() -> OpenAI.
// https://learn.microsoft.com/javascript/api/overview/azure/ai-projects-readme
export function textResponse(text: string) {
  return [
    {
      type: "message",
      id: "message-output",
      role: "assistant",
      status: "completed",
      content: [{ type: "output_text", text, annotations: [] }],
    },
  ];
}

export function toolCall(name: string, args: Record<string, unknown>, id = "tool-call") {
  return [
    {
      type: "function_call",
      id: `item-${id}`,
      call_id: id,
      name,
      arguments: JSON.stringify(args),
      status: "completed",
    },
  ];
}

class MessageActivity {
  type = "message";
  aiGenerated = false;
  feedback = false;
  citations: unknown[] = [];
  attachments: unknown[] = [];

  constructor(public text = "") {}
  addAiGenerated() {
    this.aiGenerated = true;
    return this;
  }
  addFeedback() {
    this.feedback = true;
    return this;
  }
  addCitation(position: number, citation: unknown) {
    this.citations.push({ position, citation });
    return this;
  }
}

export function createNodeRuntime(variant: NodeVariant, cloud = false) {
  const files = renderNode(variant, true);
  if (variant.family === "custom-copilot-rag-custom-api") {
    // The checked-in floor is intentionally empty; this models the selected OpenAPI operation.
    files.set(path.join("src", "app", "functions.json"), JSON.stringify(customApiFunctions));
  }
  const root = path.resolve(
    __dirname,
    "generated",
    variant.channel,
    variant.family,
    variant.language
  );
  const modules = new Map<string, { exports: any }>();
  const handlers = new Map<string, (...args: any[]) => Promise<any>>();
  const requests: any[] = [];
  const replies: any[][] = [];
  const responses = new Map<string, any>();
  const conversations = new Map<string, any[]>();
  const projects: Array<{ endpoint: string; credential: any }> = [];
  const credentials: string[] = [];
  const credentialsUsed: string[] = [];
  const sent: any[] = [];
  const chunks: any[] = [];
  const log = {
    log: vi.fn(),
    debug: vi.fn(),
    warn: vi.fn(),
    error: vi.fn(),
    info: vi.fn(),
    child: vi.fn(),
  };
  log.child.mockReturnValue(log);
  const env = {
    FOUNDRY_PROJECT_ENDPOINT: projectEndpoint,
    FOUNDRY_MODEL_DEPLOYMENT_NAME: modelDeployment,
    FOUNDRY_EMBEDDING_DEPLOYMENT_NAME: embeddingDeployment,
    RUNNING_ON_AZURE: cloud ? "1" : "0",
    FOUNDRY_MANAGED_IDENTITY_CLIENT_ID: "foundry-model-managed-identity",
    CLIENT_ID: "hosting-managed-identity",
    BOT_TYPE: cloud ? "UserAssignedMsi" : "SingleTenant",
    // Competing credential sources must never be selected for model inference.
    AZURE_CLIENT_ID: "unrelated-service-principal",
    AZURE_CLIENT_SECRET: "competing-application-secret",
    AZURE_TENANT_ID: "competing-tenant",
    OPENAI_API_KEY: "competing-openai-key",
    AZURE_OPENAI_API_KEY: "competing-azure-model-key",
    AOAI_API_KEY: "competing-collaborator-key",
    SECRET_AZURE_OPENAI_API_KEY: "competing-toolkit-key",
    AZURE_SEARCH_KEY: "unchanged-search-key",
    AZURE_SEARCH_ENDPOINT: "https://runtime.search.windows.net",
    TEAMSFX_FOUNDRY_PROJECT_ENABLED: "false",
  };
  let credentialFailure: Error | undefined;
  const getToken = vi.fn(async () => {
    if (credentialFailure) {
      throw credentialFailure;
    }
    return { token: "fake-token-do-not-emit", expiresOnTimestamp: Date.now() + 60000 };
  });
  class AzureCliCredential {
    kind = "cli";
    getToken = () => {
      credentialsUsed.push(this.kind);
      return getToken();
    };
    constructor() {
      credentials.push(this.kind);
    }
  }
  class ManagedIdentityCredential {
    kind = "managed";
    getToken = () => {
      credentialsUsed.push(this.kind);
      return getToken();
    };
    constructor(public options?: unknown) {
      credentials.push(this.kind);
    }
  }
  class ForbiddenCredential {
    constructor() {
      expect.fail(
        "FP-DEBUG-03 / FP-CLOUD-06: model authentication must not use a credential chain"
      );
    }
  }
  const effectiveInput = (request: any): any[] => {
    const previous = responses.get(request.previous_response_id);
    const conversationId =
      typeof request.conversation === "string" ? request.conversation : request.conversation?.id;
    const current =
      typeof request.input === "string"
        ? [{ role: "user", content: request.input }]
        : (request.input ?? []);
    return [
      ...(previous ? [...effectiveInput(previous.request), ...previous.output] : []),
      ...(conversationId ? (conversations.get(conversationId) ?? []) : []),
      ...current,
    ];
  };
  const create = vi.fn(async (request: any) => {
    expect(request.model, "Responses must receive the configured deployment").toBe(modelDeployment);
    expect(request.input ?? request.conversation).toBeDefined();
    expect(request.messages, "Responses input is not Chat Completions messages").toBeUndefined();
    expect(request.response_format, "Responses structured output uses text.format").toBeUndefined();
    for (const tool of request.tools ?? []) {
      expect(tool.type).toBe("function");
      expect(tool.name).toBeTypeOf("string");
      expect(tool.function, "Responses function tools have a flat definition").toBeUndefined();
    }
    if (Array.isArray(request.input)) {
      for (const item of request.input) {
        if (item.role) {
          expect(["user", "assistant", "system", "developer"]).toContain(item.role);
        }
      }
    }
    requests.push(JSON.parse(JSON.stringify(request)));
    await projects.at(-1)?.credential.getToken("https://ai.azure.com/.default");
    const output = replies.shift() ?? textResponse("Foundry answer");
    const response = {
      id: `response-${requests.length}`,
      object: "response",
      status: "completed",
      model: modelDeployment,
      output,
      output_text: output
        .filter((item) => item.type === "message")
        .flatMap((item) => item.content.map((part: any) => part.text))
        .join(""),
    };
    responses.set(response.id, { ...response, request });
    if (!request.stream) {
      return response;
    }
    return (async function* () {
      yield { type: "response.created", response: { ...response, output: [], output_text: "" } };
      for (const delta of response.output_text.match(/.{1,7}/g) ?? []) {
        yield {
          type: "response.output_text.delta",
          item_id: "message-output",
          output_index: 0,
          content_index: 0,
          delta,
        };
      }
      yield { type: "response.completed", response };
    })();
  });
  const embeddings = vi.fn(async (request: any) => {
    expect(request.model).toBe(embeddingDeployment);
    expect(typeof request.input).toBe("string");
    return {
      object: "list",
      data: [{ object: "embedding", index: 0, embedding: [0.2, 0.4, 0.8] }],
    };
  });
  const openai = {
    responses: { create },
    conversations: {
      create: vi.fn(async (options?: any) => {
        const id = `conversation-${conversations.size}`;
        conversations.set(id, options?.items ?? []);
        return { id };
      }),
      items: {
        create: vi.fn(async (id: string, options: any) => {
          expect(conversations.has(id)).toBe(true);
          conversations.get(id)?.push(...options.items);
        }),
      },
    },
  };
  const embeddingEndpoints: string[] = [];
  class KeylessEmbeddingClient {
    embeddings: { create: (request: any) => ReturnType<typeof embeddings> };
    constructor(options: any) {
      // Project endpoints route Responses, not embeddings. Use the same account's resource API.
      const endpoint = new URL(options.baseURL ?? options.endpoint);
      expect(["runtime.openai.azure.com", "runtime.services.ai.azure.com"]).toContain(
        endpoint.hostname
      );
      expect(endpoint.protocol).toBe("https:");
      expect(endpoint.pathname).not.toContain("/api/projects/");
      if (options.baseURL) {
        expect(endpoint.pathname).toMatch(/^\/openai\/v1\/?$/);
      }
      embeddingEndpoints.push(endpoint.href);
      const tokenProvider = options.azureADTokenProvider ?? options.apiKey;
      expect(
        typeof tokenProvider,
        "Embeddings require an Entra token provider, never a model key"
      ).toBe("function");
      this.embeddings = {
        create: async (request: any) => {
          await tokenProvider();
          return embeddings(request);
        },
      };
    }
  }
  class AIProjectClient {
    constructor(endpoint: string, credential: any) {
      expect(endpoint).toBe(projectEndpoint);
      expect(["cli", "managed"]).toContain(credential.kind);
      projects.push({ endpoint, credential });
    }
    getOpenAIClient = () => openai;
  }
  class App {
    constructor(..._options: unknown[]) {
      void _options;
    }
    on(name: string, handler: (...args: any[]) => Promise<any>) {
      handlers.set(name, handler);
      return this;
    }
    onActivity = this.on;
    onConversationUpdate = this.on;
    start = vi.fn(async () => {});
  }
  class LocalStorage {
    private values = new Map<string, unknown>();
    get = (key: string) => this.values.get(key);
    set = (key: string, value: unknown) => this.values.set(key, value);
  }
  const search = vi.fn(async () => ({
    results: (async function* () {
      yield {
        document: {
          docId: "policy",
          docTitle: "Benefits Policy",
          description: "Employees receive 25 days of annual leave.",
        },
      };
    })(),
  }));
  class SearchClient {
    constructor(..._args: unknown[]) {
      void _args;
    }
    search = search;
  }
  const customApi = vi.fn(async (args: any) => ({
    type: "message",
    attachments: [
      {
        contentType: "application/vnd.microsoft.card.adaptive",
        content: { type: "AdaptiveCard", body: [{ type: "TextBlock", text: args.query.city }] },
      },
    ],
  }));
  const resolveFile = (name: string) => path.relative(root, path.resolve(name));
  const read = (name: string) => {
    const relative = resolveFile(name);
    const text = files.get(relative);
    if (text === undefined) {
      expect.fail(`Generated runtime tried to read an absent asset: ${relative}`);
    }
    return text;
  };
  const fs = {
    readFileSync: read,
    existsSync: (name: string) => {
      const relative = resolveFile(name);
      return (
        files.has(relative) || [...files.keys()].some((key) => key.startsWith(relative + path.sep))
      );
    },
    readdirSync: (directory: string) => {
      const relative = resolveFile(directory);
      return [...files.keys()]
        .filter((key) => path.dirname(key) === relative)
        .map((key) => path.basename(key))
        .sort();
    },
  };
  const externals: Record<string, any> = {
    "@azure/ai-projects": { AIProjectClient },
    openai: Object.assign(KeylessEmbeddingClient, {
      OpenAI: KeylessEmbeddingClient,
      AzureOpenAI: KeylessEmbeddingClient,
      default: KeylessEmbeddingClient,
    }),
    "@azure/identity": {
      AzureCliCredential,
      ManagedIdentityCredential,
      DefaultAzureCredential: ForbiddenCredential,
      EnvironmentCredential: ForbiddenCredential,
      ClientSecretCredential: ForbiddenCredential,
      getBearerTokenProvider: (credential: any, scope: string) => async () =>
        (await credential.getToken(scope)).token,
    },
    "@azure/search-documents": {
      SearchClient,
      AzureKeyCredential: class {
        constructor(public key: string) {}
      },
    },
    "@microsoft/agents-activity": { ActivityTypes: { Message: "message" } },
    "@microsoft/agents-hosting": {
      AgentApplication: App,
      AgentApplicationBuilder: class {
        build = () => new App();
      },
      MemoryStorage: LocalStorage,
      MessageFactory: { attachment: (attachment: unknown) => ({ attachments: [attachment] }) },
    },
    "@microsoft/teams.apps": { App },
    "@microsoft/teams.common": {
      LocalStorage,
      ConsoleLogger: class {
        constructor() {
          return log;
        }
      },
    },
    "@microsoft/teams.api": { MessageActivity },
    "chrono-node": { parse: () => [] },
    fs,
    "node:fs": fs,
    "fs-extra": fs,
    path,
    "node:path": path,
  };
  const load = (relative: string): any => {
    const name = [relative, `${relative}.${variant.extension}`, `${relative}.json`].find(
      (candidate) => files.has(candidate)
    );
    if (!name) {
      expect.fail(`Generated application module not found: ${relative}`);
    }
    const cached = modules.get(name);
    if (cached) {
      return cached.exports;
    }
    if (name.endsWith(".json")) {
      return JSON.parse(files.get(name)!);
    }
    const module = { exports: {} };
    modules.set(name, module);
    const requireModule = (specifier: string): any => {
      if (specifier.startsWith(".")) {
        const resolved = path.normalize(path.join(path.dirname(name), specifier));
        if (variant.family === "custom-copilot-rag-custom-api" && /[\\/]handlers$/.test(resolved)) {
          // The generated OpenAPI handler is an external API boundary. Do not stub the tool loop.
          return { getForecastHandler: customApi };
        }
        return load(resolved);
      }
      if (specifier in externals) {
        return externals[specifier];
      }
      expect.fail(
        `FP-CREATE-05/08: modern ${variant.key} must use Foundry Responses, not ${specifier}`
      );
    };
    const source = ts.transpileModule(files.get(name)!, {
      fileName: name,
      compilerOptions: {
        module: ts.ModuleKind.CommonJS,
        target: ts.ScriptTarget.ES2022,
        esModuleInterop: true,
        allowJs: true,
      },
    }).outputText;
    const wrapper = runInNewContext(
      "(function(require, module, exports, __dirname, __filename) {" + source + "\n})",
      { process: { env, cwd: () => root }, console: log, Date, URL, setTimeout, clearTimeout },
      { filename: path.join(root, name), timeout: 5000 }
    );
    wrapper(
      requireModule,
      module,
      module.exports,
      path.join(root, path.dirname(name)),
      path.join(root, name)
    );
    return module.exports;
  };
  const message = async (text: string, conversation = "chat-a", user = "alice", group = true) => {
    const activity = {
      type: "message",
      text,
      id: `${conversation}-${sent.length}`,
      conversation: {
        id: conversation,
        isGroup: group,
        conversationType: group ? "groupChat" : "personal",
      },
      from: { id: user, name: user },
    };
    const send = async (value: any) => {
      sent.push(value);
      return { id: `sent-${sent.length}` };
    };
    const handler = handlers.get("message");
    expect(handler, "Generated channel must register its real message handler").toBeDefined();
    await handler!(
      {
        activity,
        send,
        sendActivity: send,
        stream: { emit: (chunk: any) => chunks.push(chunk) },
      },
      {}
    );
  };
  const start = () => {
    const entry =
      variant.family === "basic-custom-engine-agent" || variant.family === "weather-agent"
        ? path.join("src", `agent.${variant.extension}`)
        : path.join("src", "app", `app.${variant.extension}`);
    return load(entry);
  };
  return {
    files,
    load,
    start,
    message,
    handlers,
    requests,
    replies,
    projects,
    credentials,
    credentialsUsed,
    sent,
    chunks,
    create,
    embeddings,
    embeddingEndpoints,
    search,
    customApi,
    log,
    getToken,
    effectiveInput,
    failCredential: (error: Error) => {
      credentialFailure = error;
    },
  };
}
