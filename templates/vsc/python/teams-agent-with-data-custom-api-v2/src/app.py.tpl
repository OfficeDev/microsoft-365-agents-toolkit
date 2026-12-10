{{^useFoundryProject}}
import asyncio
import json
import os

from azure.identity import ManagedIdentityCredential
from microsoft_teams.ai import ChatPrompt, ListMemory, Function
from microsoft_teams.ai.ai_model import AIModel
from microsoft_teams.apps import App, ActivityContext
from microsoft_teams.openai import OpenAICompletionsAIModel
from microsoft_teams.api import MessageActivity, MessageActivityInput, MessageSubmitActionInvokeActivity
from openai import OpenAIError

from config import Config
from handlers import //Replace with functions to be imported

config = Config()

# Load instructions from file
def load_instructions() -> str:
    """Load instructions from instructions.txt file"""
    try:
        with open(os.path.join(os.path.dirname(__file__), "instructions.txt"), "r", encoding="utf-8") as f:
            return f.read().strip()
    except FileNotFoundError:
        return "You are a helpful assistant."

INSTRUCTIONS = load_instructions()

def get_openai_error_message(error: OpenAIError) -> str:
    body = getattr(error, "body", None)
    if isinstance(body, dict):
        error_body = body.get("error")
        if isinstance(error_body, dict):
            message = error_body.get("message")
            if isinstance(message, str) and message:
                return message

    message = getattr(error, "message", None)
    if isinstance(message, str) and message:
        return message

    return error.__class__.__name__

def load_function_definitions():
    functions_path = os.path.join(os.path.dirname(__file__), 'functions.json')
    with open(functions_path, 'r', encoding='utf-8') as f:
        return json.load(f)

function_defs = load_function_definitions()

def create_token_factory():
    def get_token(scopes, tenant_id=None):
        credential = ManagedIdentityCredential(client_id=config.APP_ID)
        if isinstance(scopes, str):
            scopes_list = [scopes]
        else:
            scopes_list = scopes
        token = credential.get_token(*scopes_list)
        return token.token
    return get_token

app = App(
    token=create_token_factory() if config.APP_TYPE == "UserAssignedMsi" else None,
    skip_auth=not config.APP_ID,
)

{{#useAzureOpenAI}}
model = OpenAICompletionsAIModel(
    key=config.AZURE_OPENAI_API_KEY,
    model=config.AZURE_OPENAI_DEPLOYMENT_NAME,
    azure_endpoint=config.AZURE_OPENAI_ENDPOINT,
    api_version="2024-10-21"
)
{{/useAzureOpenAI}}  

{{#useOpenAI}}
model = OpenAICompletionsAIModel(
    key=config.OPENAI_API_KEY,
    model=config.OPENAI_MODEL_NAME
)
{{/useOpenAI}}

conversation_store: dict[str, ListMemory] = {}

def get_or_create_conversation_memory(conversation_id: str) -> ListMemory:
    """Get or create conversation memory for a specific conversation"""
    if conversation_id not in conversation_store:
        conversation_store[conversation_id] = ListMemory()
    return conversation_store[conversation_id]

async def handle_stateful_conversation(model: AIModel, ctx: ActivityContext[MessageActivity]) -> None:
    """Example of stateful conversation handler that maintains conversation history"""
    # Retrieve existing conversation memory or initialize new one
    memory = get_or_create_conversation_memory(ctx.activity.conversation.id)

    prompt = ChatPrompt(model=model)
    
    def make_handler(fn, ctx):
        async def handler(parameters):
            result = await fn(parameters)
            await ctx.send(result)
            return "results are shown already. completed."
        return handler

    // Replace with function definition code

    try:
        chat_result = await prompt.send(
            input=ctx.activity.text, 
            memory=memory,
            instructions=INSTRUCTIONS
        )
    except OpenAIError as e:
        print(f"Error sending chat prompt: {get_openai_error_message(e)}")
        await ctx.send(MessageActivityInput(text="An error occurred while processing your request."))
        return

    await ctx.send(MessageActivityInput(text=chat_result.response.content).add_ai_generated().add_feedback())

@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    """Handle messages using stateful conversation"""
    await handle_stateful_conversation(model, ctx)

@app.on_message_submit_feedback
async def handle_message_feedback(ctx: ActivityContext[MessageSubmitActionInvokeActivity]):
    """Handle feedback submission events"""
    activity = ctx.activity

    print(f"your feedback is {activity.value.action_value}")

if __name__ == "__main__":
    asyncio.run(app.start()){{/useFoundryProject}}{{#useFoundryProject}}
import asyncio
import json
from pathlib import Path
from types import SimpleNamespace

from azure.identity import ManagedIdentityCredential
from microsoft_teams.apps import App, ActivityContext
from microsoft_teams.api import MessageActivity, MessageActivityInput, MessageSubmitActionInvokeActivity

from config import Config, create_foundry_response, foundry_error_message
import handlers

config = Config()
try:
    INSTRUCTIONS = Path(__file__).with_name("instructions.txt").read_text(encoding="utf-8").strip()
except FileNotFoundError:
    INSTRUCTIONS = "You are a helpful assistant."
function_defs = json.loads(Path(__file__).with_name("functions.json").read_text(encoding="utf-8"))
tools = [
    dict(
        type="function", name=definition["name"],
        description=definition.get("description") or definition["name"],
        parameters=definition["parameters"],
    )
    for definition in function_defs.values()
]


def create_token_factory():
    def get_token(scopes, tenant_id=None):
        with ManagedIdentityCredential(client_id=config.APP_ID) as credential:
            scopes_list = [scopes] if isinstance(scopes, str) else scopes
            return credential.get_token(*scopes_list).token
    return get_token


app = App(
    token=create_token_factory() if config.APP_TYPE == "UserAssignedMsi" else None,
    skip_auth=not config.APP_ID,
)
conversation_store: dict[str, str] = {}
conversation_locks: dict[str, asyncio.Lock] = {}


@app.on_message
async def handle_message(ctx: ActivityContext[MessageActivity]):
    conversation_id = ctx.activity.conversation.id
    async with conversation_locks.setdefault(conversation_id, asyncio.Lock()):
        previous_response_id = conversation_store.get(conversation_id)
        input = ctx.activity.text
        try:
            while True:
                response = await create_foundry_response(
                    input=input, instructions=INSTRUCTIONS,
                    previous_response_id=previous_response_id, tools=tools,
                )
                previous_response_id = response.id
                calls = [item for item in response.output if item.type == "function_call"]
                if not calls:
                    break
                input = []
                for call in calls:
                    if call.name not in function_defs:
                        raise ValueError("The model requested an unregistered API operation.")
                    handler = getattr(handlers, call.name)
                    parameters = json.loads(call.arguments)
                    # Generated handlers read attributes; path/query remain dictionaries.
                    parameters["path"] = parameters.get("path") or {}
                    parameters["query"] = parameters.get("query") or {}
                    result = await handler(SimpleNamespace(**parameters))
                    if result is not None:
                        await ctx.send(result)
                    output = (
                        result if isinstance(result, str)
                        else result.model_dump_json() if hasattr(result, "model_dump_json")
                        else json.dumps(result)
                    )
                    input.append(dict(
                        type="function_call_output", call_id=call.call_id, output=output
                    ))
        except Exception:
            await ctx.send(MessageActivityInput(text=foundry_error_message()))
            return
        conversation_store[conversation_id] = response.id
        await ctx.send(
            MessageActivityInput(text=response.output_text).add_ai_generated().add_feedback()
        )


@app.on_message_submit_feedback
async def handle_message_feedback(ctx: ActivityContext[MessageSubmitActionInvokeActivity]):
    print(f"your feedback is {ctx.activity.value.action_value}")


if __name__ == "__main__":
    asyncio.run(app.start())
{{/useFoundryProject}}