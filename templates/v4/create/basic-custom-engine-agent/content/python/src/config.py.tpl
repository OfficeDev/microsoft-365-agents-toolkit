{{^useFoundryProject}}
"""
Copyright (c) Microsoft Corporation. All rights reserved.
Licensed under the MIT License.
"""

class Config:
    """Agent Configuration"""

    def __init__(self, env):
        self.PORT = 3978
        {{#useOpenAI}}
        self.openai_api_key = env["OPENAI_API_KEY"] # OpenAI API key
        self.openai_model_name = 'gpt-4o' # OpenAI model name. You can use any other model name from OpenAI.
        {{/useOpenAI}}
        {{#useAzureOpenAI}}
        self.azure_openai_api_key = env["AZURE_OPENAI_API_KEY"] # Azure OpenAI API key
        self.azure_openai_deployment_name = env["AZURE_OPENAI_DEPLOYMENT_NAME"] # Azure OpenAI model deployment name
        self.azure_openai_endpoint = env["AZURE_OPENAI_ENDPOINT"] # Azure OpenAI endpoint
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
        return (
            "The Foundry request failed. Check the project and model deployment, and ask "
            "your administrator to verify the deployed managed identity's Foundry access "
            "and allow time for role assignments to propagate."
        )
    return (
        "The Foundry request failed. Check the project and model deployment. Run az login "
        "with the intended tenant and ask an administrator to verify your Azure CLI user's "
        "Foundry access. Application credentials and model API keys are not used."
    )


async def create_foundry_response(*, input, instructions):
    async with (
        create_foundry_credential() as credential,
        AIProjectClient(
            endpoint=Config.FOUNDRY_PROJECT_ENDPOINT, credential=credential
        ) as project,
        project.get_openai_client() as client,
    ):
        return await client.responses.create(
            model=Config.FOUNDRY_MODEL_DEPLOYMENT_NAME,
            input=input,
            instructions=instructions,
        )
{{/useFoundryProject}}
