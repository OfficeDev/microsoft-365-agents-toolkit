{{^useFoundryProject}}
import asyncio
import json
import os

from azure.identity import ManagedIdentityCredential
from microsoft_teams.ai import ChatPrompt, ListMemory
from microsoft_teams.ai.ai_model import AIModel
from microsoft_teams.apps import App, ActivityContext
from microsoft_teams.openai import OpenAICompletionsAIModel
from microsoft_teams.api import CitationAppearance, MessageActivity, MessageActivityInput, MessageSubmitActionInvokeActivity
from openai import OpenAIError

from config import Config
from azure_ai_search_data_source import AzureAISearchDataSource, AzureAISearchDataSourceOptions

config = Config()

# Create Azure AI Search options
search_options = AzureAISearchDataSourceOptions(
    name="contoso-electronics-search",
    indexName="contoso-electronics", 
    azureAISearchApiKey=config.AZURE_SEARCH_KEY,
    azureAISearchEndpoint=config.AZURE_SEARCH_ENDPOINT
)

azure_ai_search = AzureAISearchDataSource(search_options)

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

    # Get existing messages for logging
    existing_messages = await memory.get_all()
    print(f"Existing messages before sending to prompt: {len(existing_messages)} messages")

    input = ctx.activity.strip_mentions_text().text

    # Create ChatPrompt with conversation-specific memory
    chat_prompt = ChatPrompt(model)

    try:
        data_context = await azure_ai_search.render_data(input)
        chat_result = await chat_prompt.send(
            input=input,
            memory=memory,
            instructions=f"{INSTRUCTIONS}\n\nAdditional Context:\n${data_context.output}"
        )
    except OpenAIError as e:
        print(f"Error generating Azure AI Search response: {get_openai_error_message(e)}")
        await ctx.send(MessageActivityInput(text="An error occurred while processing your request."))
        return

    result = None
    try:
        # Attempt to parse the response as JSON
        result = json.loads(chat_result.response.content)
    except json.JSONDecodeError as error:
        print(f"Error decoding JSON: {error}")
        await ctx.send(MessageActivityInput(text=chat_result.response.content).add_ai_generated().add_feedback())
        return


    citations = []
    position = 1
    content = ""
    if result and result.get("results") and len(result["results"]) > 0:
        for content_item in result["results"]:

            if content_item.get("citationTitle") and len(content_item["citationTitle"]) > 0:
                content += f"{content_item['answer']}[{position}]<br>"
                citations.append(
                    {
                        "id": position,
                        "title": content_item.get("citationTitle", ""),
                        "abstract": content_item.get("citationContent", "")[:160]
                    }
                )
                position += 1
            else:
                content += f"{content_item['answer']}<br>"

    message_activity = MessageActivityInput(text=content).add_ai_generated().add_feedback()
    for citation in citations:
        message_activity.add_citation(
            citation["id"],
            CitationAppearance(name=citation["title"], abstract=citation["abstract"])
        )

    await ctx.send(message_activity)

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

from azure.identity import ManagedIdentityCredential
from microsoft_teams.apps import App, ActivityContext
from microsoft_teams.api import CitationAppearance, MessageActivity, MessageActivityInput, MessageSubmitActionInvokeActivity

from config import Config, create_foundry_response, foundry_error_message
from azure_ai_search_data_source import AzureAISearchDataSource, AzureAISearchDataSourceOptions

config = Config()
azure_ai_search = AzureAISearchDataSource(AzureAISearchDataSourceOptions(
    name="contoso-electronics-search",
    indexName="contoso-electronics",
    azureAISearchApiKey=config.AZURE_SEARCH_KEY,
    azureAISearchEndpoint=config.AZURE_SEARCH_ENDPOINT,
))
try:
    INSTRUCTIONS = Path(__file__).with_name("instructions.txt").read_text(encoding="utf-8").strip()
except FileNotFoundError:
    INSTRUCTIONS = "You are a helpful assistant."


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
        try:
            query = ctx.activity.strip_mentions_text().text
            data_context = await azure_ai_search.render_data(query)
            response = await create_foundry_response(
                input=query,
                instructions=f"{INSTRUCTIONS}\n\nAdditional Context:\n{data_context.output}",
                previous_response_id=conversation_store.get(conversation_id),
            )
        except Exception:
            await ctx.send(MessageActivityInput(text=foundry_error_message()))
            return
        conversation_store[conversation_id] = response.id
        try:
            result = json.loads(response.output_text)
        except json.JSONDecodeError:
            result = None
        if not isinstance(result, dict):
            await ctx.send(
                MessageActivityInput(text=response.output_text).add_ai_generated().add_feedback()
            )
            return
        message = MessageActivityInput(text="").add_ai_generated().add_feedback()
        position = 1
        for item in result.get("results", []):
            message.text += item.get("answer", "")
            if item.get("citationTitle"):
                message.text += f"[{position}]"
                message.add_citation(
                    position,
                    CitationAppearance(
                        name=item["citationTitle"], abstract=item.get("citationContent", "")[:160]
                    ),
                )
                position += 1
            message.text += "<br>"
        await ctx.send(message)


@app.on_message_submit_feedback
async def handle_message_feedback(ctx: ActivityContext[MessageSubmitActionInvokeActivity]):
    print(f"your feedback is {ctx.activity.value.action_value}")


if __name__ == "__main__":
    asyncio.run(app.start())
{{/useFoundryProject}}