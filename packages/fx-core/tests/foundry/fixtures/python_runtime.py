# Copyright (c) Microsoft Corporation.
# Licensed under the MIT license.

"""Run generated Python, replacing external SDK/credential/channel boundaries only.

The async project contract is based on azure-ai-projects' public
samples/responses/sample_responses_basic_async.py: get_openai_client() is
synchronous; responses.create() and embeddings.create() must be awaited.
No Teams AI/ChatPrompt substitute is provided.
"""

import asyncio
import copy
import importlib
import importlib.abc
import json
import os
from pathlib import Path
import runpy
import socket
import sys
import types
import warnings


ROOT = Path(sys.argv[1])
FAMILY, SCENARIO, TARGET = sys.argv[2:5]
EXPECTED_IDENTITY = "managed" if TARGET == "cloud" else "cli"
PROJECT_ENDPOINT = "https://offline.services.ai.azure.com/api/projects/runtime-test"
EMBEDDING_ENDPOINT = "https://offline.openai.azure.com/openai/v1/"
requests = []
projects = []
clients = []
streams = []
embedding_requests = []
search_requests = []
uploads = []
tool_requests = []
credentials = []
credential_attempts = []
forbidden_attempts = []
outputs = []
warnings.simplefilter("error", RuntimeWarning)


if SCENARIO == "syntax":
    for source in ROOT.rglob("*.py"):
        compile(source.read_text(encoding="utf-8"), str(source), "exec")
    sys.exit(0)


os.environ.update(
    FOUNDRY_PROJECT_ENDPOINT=PROJECT_ENDPOINT,
    FOUNDRY_MODEL_DEPLOYMENT_NAME="chat-deployment",
    FOUNDRY_EMBEDDING_DEPLOYMENT_NAME="embedding-deployment",
    FOUNDRY_MANAGED_IDENTITY_CLIENT_ID="foundry-hosting-identity",
    AZURE_SEARCH_KEY="search-key",
    AZURE_SEARCH_ENDPOINT="https://offline.search.windows.net",
    CLIENT_ID="channel-application",
    CLIENT_SECRET="channel-secret-not-a-model-credential",
    AZURE_CLIENT_ID="competing-environment-identity",
    AZURE_TENANT_ID="competing-environment-tenant",
    AZURE_CLIENT_SECRET="competing-environment-secret",
    OPENAI_API_KEY="competing-model-key",
    AZURE_OPENAI_API_KEY="competing-model-key",
    AZURE_OPENAI_ENDPOINT="https://legacy.openai.azure.com",
    AZURE_OPENAI_DEPLOYMENT_NAME="legacy-deployment",
    AZURE_OPENAI_EMBEDDING_DEPLOYMENT="legacy-embedding",
    BOT_TYPE="UserAssignedMsi" if TARGET == "cloud" else "",
    TEAMSFX_FOUNDRY_PROJECT_ENABLED="false",
)
if SCENARIO != "denied":
    os.environ.pop("OPENAI_API_KEY", None)
    os.environ.pop("AZURE_OPENAI_API_KEY", None)
if TARGET == "cloud":
    os.environ["RUNNING_ON_AZURE"] = "1"
else:
    os.environ.pop("RUNNING_ON_AZURE", None)
    os.environ.pop("WEBSITE_SITE_NAME", None)

sys.path[:0] = [str(ROOT / "src"), str(ROOT / "src" / "indexers"), str(ROOT)]
os.chdir(ROOT)


def no_network(*args, **kwargs):
    raise AssertionError("Offline generated-runtime test attempted a real network call")


original_connect = socket.socket.connect


def offline_connect(sock, address):
    # Windows' asyncio event loop creates a loopback socket pair internally.
    if isinstance(address, tuple) and address[0] in ("127.0.0.1", "::1", "localhost"):
        return original_connect(sock, address)
    return no_network()


socket.create_connection = no_network
socket.socket.connect = offline_connect


class ForbidDeprecatedWrappers(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname.startswith(("microsoft_teams.ai", "microsoft_teams.openai")):
            raise AssertionError(
                "Modern output must replace deprecated Teams AI wrappers with async project Responses"
            )
        return None


sys.meta_path.insert(0, ForbidDeprecatedWrappers())


def module(name, **members):
    parent, _, child = name.rpartition(".")
    if parent and parent not in sys.modules:
        module(parent)
    result = types.ModuleType(name)
    result.__path__ = []
    result.__dict__.update(members)
    sys.modules[name] = result
    if parent:
        setattr(sys.modules[parent], child, result)
    return result


class Value(types.SimpleNamespace):
    def model_dump(self, **kwargs):
        return vars(self)

    def model_dump_json(self, **kwargs):
        return json.dumps(vars(self))

    @classmethod
    def __class_getitem__(cls, item):
        return cls


class Message(Value):
    def __init__(self, text="", **kwargs):
        super().__init__(text=text, ai_generated=False, feedback=False, citations=[], **kwargs)

    def add_ai_generated(self):
        self.ai_generated = True
        return self

    def add_feedback(self):
        self.feedback = True
        return self

    def add_citation(self, position, appearance):
        self.citations.append((position, appearance))
        return self


class Activity(Value):
    def strip_mentions_text(self):
        return self


class Stream:
    def __init__(self):
        self.events = []

    def emit(self, event):
        self.events.append(event)
        outputs.append(event)


class Context:
    def __init__(self, conversation, text, group=False):
        self.activity = Activity(
            text=text,
            conversation=Value(id=conversation, is_group=group),
            from_property=Value(id=conversation),
            recipient=Value(id="agent"),
            channel_id="msteams",
        )
        self.stream = Stream()
        self.sent = []

    async def send(self, message):
        self.sent.append(message)
        outputs.append(message)

    async def send_activity(self, message):
        await self.send(message)


class App:
    def __init__(self, *args, **kwargs):
        self.feedback_handler = None

    def on_message(self, handler):
        self.message_handler = handler
        return handler

    def on_message_submit_feedback(self, handler):
        self.feedback_handler = handler
        return handler

    async def start(self):
        raise AssertionError("Tests must not launch a channel server")

    @classmethod
    def __class_getitem__(cls, item):
        return cls

    def activity(self, kind):
        return self.on_message

    def conversation_update(self, kind):
        return lambda handler: handler

    def error(self, handler):
        return handler


class Adapter:
    def __init__(self, *args, **kwargs):
        pass


class State(dict):
    def __init__(self):
        super().__init__()
        self.conversation = {}
        self.user = {}
        self.temp = {}


class AsyncCredential:
    kind = None

    def __init__(self, *args, **kwargs):
        self.closed = False
        credentials.append(self)

    async def get_token(self, *scopes, **kwargs):
        credential_attempts.append(self.kind)
        assert self.kind == EXPECTED_IDENTITY, (
            f"Foundry selected {self.kind}, expected only {EXPECTED_IDENTITY}"
        )
        assert scopes == ("https://ai.azure.com/.default",), scopes
        if SCENARIO == "denied":
            raise PermissionError(f"{self.kind} identity denied access to the Foundry project")
        return Value(token="offline-access-token-never-log", expires_on=9999999999)

    async def close(self):
        self.closed = True

    async def __aenter__(self):
        return self

    async def __aexit__(self, *args):
        await self.close()


class AzureCliCredential(AsyncCredential):
    kind = "cli"


class ManagedIdentityCredential(AsyncCredential):
    kind = "managed"

    def __init__(self, *args, **kwargs):
        assert kwargs.get("client_id") == "foundry-hosting-identity", (
            "Select the hosting identity, not a competing AZURE_CLIENT_ID"
        )
        super().__init__(*args, **kwargs)


class TokenProvider:
    def __init__(self, credential, scopes):
        assert isinstance(credential, AsyncCredential)
        assert scopes == ("https://ai.azure.com/.default",), scopes
        self.credential = credential
        self.scopes = scopes

    async def __call__(self):
        return (await self.credential.get_token(*self.scopes)).token


def get_bearer_token_provider(credential, *scopes):
    return TokenProvider(credential, scopes)


class SyncChannelCredential:
    def __init__(self, *args, **kwargs):
        pass

    def get_token(self, *scopes, **kwargs):
        return Value(token="channel-only-token", expires_on=9999999999)


def forbidden_credential(*args, **kwargs):
    forbidden_attempts.append("credential-chain/application-credential")
    raise AssertionError("Foundry must not use a credential chain or application credentials")


def forbidden_model(*args, **kwargs):
    forbidden_attempts.append("non-project/key-based-model")
    raise AssertionError("Modern inference must use azure.ai.projects.aio.AIProjectClient")


class OpenAIError(Exception):
    pass


class Response(Value):
    def __init__(self, number, text, tool=False):
        items = [
            Value(
                type="function_call",
                id=f"function-{number}",
                call_id="company-call",
                name="get_company",
                arguments=json.dumps({"path": {}, "query": {"id": "contoso"}, "body": None}),
            )
        ] if tool else [
            Value(
                type="message",
                id=f"message-{number}",
                role="assistant",
                content=[Value(type="output_text", text=text, annotations=[])],
            )
        ]
        super().__init__(id=f"response-{number}", output_text="" if tool else text, output=items)


class Events:
    def __init__(self, response):
        self.response = response
        self.closed = False
        streams.append(self)

    def __aiter__(self):
        async def events():
            yield Value(type="response.created", response=self.response)
            for delta in ["Foundry ", "reply"]:
                yield Value(type="response.output_text.delta", delta=delta)
            yield Value(type="response.completed", response=self.response)
        return events()

    async def close(self):
        self.closed = True


OMITTED_RESPONSE_ID = object()


class Responses:
    def __init__(self, credential):
        self.credential = credential

    async def create(
        self, *, model, input, instructions=None, previous_response_id=OMITTED_RESPONSE_ID,
        tools=None, stream=False, temperature=None, store=None, text=None,
        max_output_tokens=None, conversation=None, tool_choice=None,
        parallel_tool_calls=None, metadata=None,
    ):
        if previous_response_id is None:
            raise OpenAIError("Expected string, got Null")
        if previous_response_id is OMITTED_RESPONSE_ID:
            previous_response_id = None
        request = copy.deepcopy(dict(
            model=model, input=input, instructions=instructions,
            previous_response_id=previous_response_id, tools=tools, stream=stream,
            conversation=conversation, identity=self.credential.kind,
        ))
        requests.append(request)
        assert model == "chat-deployment", f"Wrong Foundry deployment: {model}"
        await self.credential.get_token("https://ai.azure.com/.default")
        request["authenticated"] = True
        content = json.dumps({
            "results": [{
                "answer": "Contoso answer",
                "citationTitle": "Contoso source",
                "citationContent": "c" * 200,
            }]
        }) if SCENARIO == "retrieval" else "Foundry reply"
        response = Response(len(requests), content, SCENARIO == "tool" and len(requests) == 1)
        request["response_id"] = response.id
        return Events(response) if stream else response


class Embeddings:
    def __init__(self, token_provider, endpoint):
        self.token_provider = token_provider
        self.endpoint = endpoint

    async def create(self, *, model, input, dimensions=None, encoding_format=None):
        assert model == "embedding-deployment", model
        assert input, "Embeddings require the query/document text"
        await self.token_provider()
        embedding_requests.append(dict(
            model=model, input=input, identity=self.token_provider.credential.kind,
            endpoint=self.endpoint,
        ))
        return Value(data=[Value(embedding=[0.1, 0.2, 0.3])])


class UnsupportedProjectEmbeddings:
    async def create(self, **kwargs):
        raise AssertionError(
            "The Foundry project endpoint does not route embeddings; use the keyless resource endpoint"
        )


class ProjectOpenAI:
    def __init__(self, credential):
        self.closed = False
        clients.append(self)
        self.responses = Responses(credential)
        self.embeddings = UnsupportedProjectEmbeddings()

    async def close(self):
        self.closed = True

    async def __aenter__(self):
        return self

    async def __aexit__(self, *args):
        await self.close()


class AsyncOpenAI(ProjectOpenAI):
    def __init__(self, *, base_url, api_key, **kwargs):
        self.closed = False
        clients.append(self)
        if not isinstance(api_key, TokenProvider):
            forbidden_attempts.append("key-based-embedding-client")
        assert base_url.rstrip("/") == EMBEDDING_ENDPOINT.rstrip("/"), (
            "Embeddings must use the same Foundry account's resource OpenAI v1 endpoint"
        )
        assert isinstance(api_key, TokenProvider), (
            "Resource embeddings require an async Entra token provider, never a model key"
        )
        self.embeddings = Embeddings(api_key, base_url)


class AIProjectClient:
    def __init__(self, endpoint, credential, **kwargs):
        self.closed = False
        assert endpoint == PROJECT_ENDPOINT, endpoint
        assert isinstance(credential, AsyncCredential), (
            "Async AIProjectClient requires azure.identity.aio credentials, not sync credentials"
        )
        assert credential.kind == EXPECTED_IDENTITY, (
            f"Project client used {credential.kind}, expected {EXPECTED_IDENTITY}"
        )
        assert "api_key" not in kwargs, "Project inference must remain keyless"
        self.credential = credential
        projects.append(self)

    def get_openai_client(self, **kwargs):
        assert "api_key" not in kwargs, "Do not override project authentication with model keys"
        assert "base_url" not in kwargs, "Do not bypass the Foundry project endpoint"
        return ProjectOpenAI(self.credential)

    async def close(self):
        self.closed = True

    async def __aenter__(self):
        return self

    async def __aexit__(self, *args):
        await self.close()


class SearchClient:
    def __init__(self, *args, **kwargs):
        pass

    def search(self, **kwargs):
        search_requests.append(kwargs)
        return [dict(docTitle="Contoso source", description="Retrieved Contoso benefits document")]

    def merge_or_upload_documents(self, documents):
        uploads.extend(documents)
        return []

    def create_or_update_index(self, index):
        return index


class AzureKeyCredential:
    def __init__(self, key):
        assert key == "search-key", "Preserve existing Azure AI Search authentication"


class AdaptiveCard(dict):
    @classmethod
    def model_validate(cls, data):
        return cls(data)


class OpenAPIClient:
    def load_spec_from_file(self, path):
        return self

    def get_company(self, **kwargs):
        tool_requests.append(kwargs)
        return Value(status_code=200, text=json.dumps({"name": "Contoso"}), reason="OK")


module("dotenv", load_dotenv=lambda *args, **kwargs: None)
module("azure.identity",
       ManagedIdentityCredential=SyncChannelCredential,
       AzureCliCredential=forbidden_credential,
       DefaultAzureCredential=forbidden_credential,
       ClientSecretCredential=forbidden_credential)
module("azure.identity.aio",
       AzureCliCredential=AzureCliCredential,
       ManagedIdentityCredential=ManagedIdentityCredential,
       get_bearer_token_provider=get_bearer_token_provider,
       DefaultAzureCredential=forbidden_credential,
       ClientSecretCredential=forbidden_credential)
module("azure.ai.projects", AIProjectClient=forbidden_model)
module("azure.ai.projects.aio", AIProjectClient=AIProjectClient)
module("openai", OpenAIError=OpenAIError, APIError=OpenAIError,
       AuthenticationError=OpenAIError, PermissionDeniedError=OpenAIError,
       OpenAI=forbidden_model, AzureOpenAI=forbidden_model,
       AsyncOpenAI=AsyncOpenAI, AsyncAzureOpenAI=forbidden_model)
module("microsoft_teams.apps", App=App, ActivityContext=Value)
module("microsoft_teams.api",
       MessageActivity=Activity, MessageActivityInput=Message,
       MessageSubmitActionInvokeActivity=Activity, CitationAppearance=Value)
module("microsoft_teams.cards", AdaptiveCard=AdaptiveCard)
module("microsoft_agents.hosting.core", AgentApplication=App, TurnState=State,
       TurnContext=Context, MemoryStorage=Adapter)
module("microsoft_agents.activity", load_configuration_from_env=lambda env: {},
       ActivityTypes=Value(message="message"))
module("microsoft_agents.hosting.aiohttp", CloudAdapter=Adapter)
module("microsoft_agents.authentication.msal", MsalConnectionManager=Adapter)
module("azure.core.credentials", AzureKeyCredential=AzureKeyCredential)
module("azure.core.exceptions", ServiceRequestError=OpenAIError,
       HttpResponseError=OpenAIError, ClientAuthenticationError=OpenAIError)
module("azure.search.documents", SearchClient=SearchClient)
module("azure.search.documents.models", VectorizedQuery=Value)
module("azure.search.documents.indexes", SearchIndexClient=SearchClient)
module("azure.search.documents.indexes.models", **{
    name: Value for name in [
        "SearchIndex", "SimpleField", "SearchableField", "SearchField",
        "CorsOptions", "VectorSearch", "VectorSearchProfile", "HnswAlgorithmConfiguration",
    ]
}, SearchFieldDataType=Value(
    String="string", Single="single", Collection=lambda value: [value]
))

# Leave the generated adaptive-card renderer and generated handler code real;
# replace only their external HTTP/OpenAPI client boundary.
lib = module("lib")
lib.__path__ = [str(ROOT / "src" / "lib")]
module("lib.requests_openapi", OpenAPIClient=OpenAPIClient)


def request_text(request):
    return json.dumps({
        key: request.get(key) for key in ["input", "instructions"]
    }, default=lambda value: vars(value))


async def turn(app, conversation, text, group=False, state=None):
    context = Context(conversation, text, group)
    if FAMILY == "basic-custom-engine-agent":
        await app.on_message(context, state if state is not None else State())
    else:
        await app.handle_message(context)
    return context


def assert_identity(require_project=True):
    if require_project:
        assert projects, "Generated runtime never constructed an async Foundry project client"
    assert credentials, "Generated runtime never selected an explicit async credential"
    assert {credential.kind for credential in credentials} == {EXPECTED_IDENTITY}
    if require_project:
        assert requests, "Message handling never awaited project_client.responses.create"
        assert {request["identity"] for request in requests} == {EXPECTED_IDENTITY}
    assert not forbidden_attempts, f"Attempted prohibited fallback: {forbidden_attempts}"
    assert all(credential.closed for credential in credentials), "Close owned async credentials"
    assert all(project.closed for project in projects), "Close owned async project clients"
    assert all(client.closed for client in clients), "Close owned async OpenAI clients"
    assert all(stream.closed for stream in streams), "Close owned response streams"


def assert_citations(context):
    messages = [message for message in context.sent if isinstance(message, Message)]
    assert messages, "RAG must send a channel message"
    message = messages[-1]
    assert "Contoso answer[1]" in message.text
    assert message.ai_generated and message.feedback, "Preserve AI and feedback annotations"
    assert len(message.citations) == 1
    position, appearance = message.citations[0]
    assert position == 1 and appearance.name == "Contoso source"
    assert appearance.abstract == "c" * 160, "Preserve bounded citation abstracts"


async def verify():
    app = importlib.import_module("agent" if FAMILY == "basic-custom-engine-agent" else "app")
    if SCENARIO == "denied":
        failure = None
        try:
            context = await turn(app, "denied-conversation", "hello")
        except PermissionError as error:
            failure = error
        embedding_denied = FAMILY == "custom-copilot-rag-azure-ai-search"
        assert_identity(require_project=not embedding_denied)
        assert credential_attempts == [EXPECTED_IDENTITY], "Do not retry with another identity"
        assert len(requests) == (0 if embedding_denied else 1), (
            "Do not retry inference or start inference after embedding authentication fails"
        )
        assert not any(request.get("authenticated") for request in requests)
        assert failure is not None or outputs, "Authentication failures must not disappear silently"
        assert failure is None, "Send actionable permission recovery through the channel"
        if failure is None:
            diagnostic = " ".join(
                str(getattr(output, "text", output)) for output in outputs
            ).lower()
            identity_labels = (
                ("managed identity", "managed-identity") if TARGET == "cloud"
                else ("azure cli", "az login", "cli user")
            )
            assert any(label in diagnostic for label in identity_labels), (
                "Identify the failed local CLI user or deployed managed identity in recovery guidance"
            )
            assert any(word in diagnostic for word in ("access", "permission", "auth", "role"))
            assert "foundry user" in diagnostic and "rbac role" in diagnostic
            assert "foundry resource" in diagnostic
            if TARGET == "local":
                assert "your account" in diagnostic
                assert "az login" in diagnostic
                assert "restart local debug" in diagnostic and "retry" in diagnostic
            else:
                assert "run az login" not in diagnostic
        assert not any(
            "Foundry reply" in str(getattr(output, "text", output)) for output in outputs
        ), "Identity failure must not produce a success response"
        return

    if SCENARIO == "conversation" and FAMILY != "basic-custom-engine-agent":
        alpha = await turn(app, "alpha", "alpha-private-context")
        await turn(app, "beta", "beta-private-context", group=True)
        group = [output for output in outputs if isinstance(output, Message) and output.text]
        assert group and any(output.text == "Foundry reply" for output in group)
        await turn(app, "alpha", "remember alpha")
        assert len(requests) == 3, "One inference turn per user message"
        assert "alpha-private-context" not in request_text(requests[1])
        assert not requests[1]["previous_response_id"], "Never reuse alpha's response id for beta"
        assert (
            requests[2]["previous_response_id"] == requests[0]["response_id"]
            or "alpha-private-context" in request_text(requests[2])
        ), "Preserve alpha's conversation across turns"
        assert "beta-private-context" not in request_text(requests[2])
        assert any(isinstance(event, str) and "Foundry " in event for event in alpha.stream.events), (
            "General agent must emit actual Responses text deltas"
        )
        assert any(
            isinstance(event, Message) and event.ai_generated and event.feedback
            for event in alpha.stream.events
        ), "Preserve direct-chat stream completion annotations"
        assert app.app.feedback_handler is not None, "Keep feedback handler registration"
        await app.app.feedback_handler(Value(
            activity=Value(value=Value(action_value="like"))
        ))
    elif SCENARIO == "retrieval":
        context = await turn(app, "rag", "company")
        assert_citations(context)
        if FAMILY == "custom-copilot-rag-customize":
            assert "Contoso_Electronics_Company_Overview.md" in request_text(requests[0])
            assert "Contoso Electronics" in request_text(requests[0])
        else:
            assert embedding_requests and embedding_requests[0]["input"] == "company"
            assert embedding_requests[0]["endpoint"].rstrip("/") == EMBEDDING_ENDPOINT.rstrip("/")
            assert search_requests and search_requests[0]["search_text"] == "company"
            vector = search_requests[0]["vector_queries"][0]
            assert vector.vector == [0.1, 0.2, 0.3] and vector.fields == "descriptionVector"
            assert "Retrieved Contoso benefits document" in request_text(requests[0])
    elif SCENARIO == "tool":
        context = await turn(app, "api", "get company contoso")
        assert len(requests) == 2, "Execute a local function and continue Responses to the final answer"
        tools = requests[0]["tools"] or []
        assert any(tool["type"] == "function" and tool["name"] == "get_company" for tool in tools)
        assert tool_requests and tool_requests[0]["_params"] == {"id": "contoso"}
        tool_outputs = [
            item for item in requests[1]["input"]
            if isinstance(item, dict) and item.get("type") == "function_call_output"
        ]
        assert len(tool_outputs) == 1 and tool_outputs[0]["call_id"] == "company-call"
        assert isinstance(tool_outputs[0]["output"], str) and tool_outputs[0]["output"]
        assert any(
            isinstance(message, AdaptiveCard) and message["body"][0]["text"] == "Contoso"
            for message in context.sent
        ), "Preserve the generated API handler's real card-rendering path"
        assert any(
            isinstance(message, Message) and message.text == "Foundry reply"
            and message.ai_generated and message.feedback for message in context.sent
        )
    else:
        context = await turn(app, "generation", "hello")
        assert "Foundry reply" in "".join(
            str(getattr(output, "text", output)) for output in outputs
        ), "Return the Responses output via the existing channel SDK"
    assert_identity()
    assert all(request.get("authenticated") for request in requests)


if SCENARIO == "indexing":
    async def no_wait(*args, **kwargs):
        pass

    asyncio.sleep = no_wait
    sys.argv = ["setup.py", "--ai-search-key", "search-key"]
    runpy.run_path(str(ROOT / "src" / "indexers" / "setup.py"), run_name="__main__")
    assert len(embedding_requests) == 3, "Embed the three real source documents asynchronously"
    assert len(uploads) == 3, "Upload indexed documents with their generated vectors"
    for document in uploads:
        data = vars(document) if not isinstance(document, dict) else document
        assert data["descriptionVector"] == [0.1, 0.2, 0.3]
        assert data["description"]
    assert {credential.kind for credential in credentials} == {"cli"}
    assert all(credential.closed for credential in credentials)
    assert all(client.closed for client in clients)
else:
    asyncio.run(verify())
