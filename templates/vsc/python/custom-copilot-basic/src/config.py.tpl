{{^useFoundryProject}}
import os

from dotenv import load_dotenv

load_dotenv()

class Config:
    """Bot Configuration"""

    PORT = 3978
    APP_ID = os.environ.get("CLIENT_ID", "")
    APP_PASSWORD = os.environ.get("CLIENT_SECRET", "")
    APP_TYPE = os.environ.get("BOT_TYPE", "")
    APP_TENANTID = os.environ.get("TENANT_ID", "")
    {{#useOpenAI}}
    OPENAI_API_KEY = os.environ["OPENAI_API_KEY"] # OpenAI API key
    OPENAI_MODEL_NAME='gpt-3.5-turbo' # OpenAI model name. You can use any other model name from OpenAI.
    {{/useOpenAI}}
    {{#useAzureOpenAI}}
    AZURE_OPENAI_API_KEY = os.environ["AZURE_OPENAI_API_KEY"] # Azure OpenAI API key
    AZURE_OPENAI_DEPLOYMENT_NAME = os.environ["AZURE_OPENAI_DEPLOYMENT_NAME"] # Azure OpenAI model deployment name
    AZURE_OPENAI_ENDPOINT = os.environ["AZURE_OPENAI_ENDPOINT"] # Azure OpenAI endpoint
    {{/useAzureOpenAI}}
{{/useFoundryProject}}
{{#useFoundryProject}}
import os

from azure.ai.projects.aio import AIProjectClient
from azure.identity.aio import AzureCliCredential, ManagedIdentityCredential
from dotenv import load_dotenv

load_dotenv()


class Config:
    PORT = 3978
    APP_ID = os.environ.get("CLIENT_ID", "")
    APP_PASSWORD = os.environ.get("CLIENT_SECRET", "")
    APP_TYPE = os.environ.get("BOT_TYPE", "")
    APP_TENANTID = os.environ.get("TENANT_ID", "")
    FOUNDRY_PROJECT_ENDPOINT = os.environ["FOUNDRY_PROJECT_ENDPOINT"]
    FOUNDRY_MODEL_DEPLOYMENT_NAME = os.environ["FOUNDRY_MODEL_DEPLOYMENT_NAME"]


def create_foundry_credential():
    if os.environ.get("RUNNING_ON_AZURE") == "1":
        return ManagedIdentityCredential(
            client_id=os.environ["FOUNDRY_MANAGED_IDENTITY_CLIENT_ID"]
        )
    return AzureCliCredential()


def foundry_error_message():
    if os.environ.get("RUNNING_ON_AZURE") == "1":
        return "Foundry access failed for the deployed managed identity. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to this managed identity on the Foundry resource. Check FOUNDRY_MANAGED_IDENTITY_CLIENT_ID, the project endpoint and model deployment. New role assignments can take a few minutes to propagate."
    return "Foundry access failed for the Azure CLI user. For permission issues, ask your administrator to assign the \"Foundry User\" RBAC role (formerly \"Azure AI User\") to your account on the Foundry resource. Run az login --tenant <your-tenant>, then restart local debug and retry your message. Also check the project endpoint and model deployment. New role assignments can take a few minutes to propagate. No other identity or model API key will be used."


async def create_foundry_response(
    *, input, instructions, previous_response_id=None, tools=None, on_delta=None
):
    async with (
        create_foundry_credential() as credential,
        AIProjectClient(
            endpoint=Config.FOUNDRY_PROJECT_ENDPOINT, credential=credential
        ) as project,
        project.get_openai_client() as client,
    ):
        options = dict(
            model=Config.FOUNDRY_MODEL_DEPLOYMENT_NAME,
            input=input,
            instructions=instructions,
        )
        if previous_response_id:
            options["previous_response_id"] = previous_response_id
        if tools:
            options["tools"] = tools
        if on_delta is None:
            return await client.responses.create(**options)
        stream = await client.responses.create(**options, stream=True)
        response = None
        try:
            async for event in stream:
                if event.type == "response.output_text.delta":
                    on_delta(event.delta)
                elif event.type == "response.completed":
                    response = event.response
        finally:
            await stream.close()
        if response is None:
            raise RuntimeError("The Foundry response stream did not complete.")
        return response
{{/useFoundryProject}}
