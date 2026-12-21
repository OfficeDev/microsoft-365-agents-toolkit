{{^useFoundryProject}}
"""
Copyright (c) Microsoft Corporation. All rights reserved.
Licensed under the MIT License.
"""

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
    {{#useAzureOpenAI}}
    AZURE_OPENAI_API_KEY = os.environ["AZURE_OPENAI_API_KEY"] # Azure OpenAI API key
    AZURE_OPENAI_DEPLOYMENT_NAME = os.environ["AZURE_OPENAI_DEPLOYMENT_NAME"] # Azure OpenAI model deployment name
    AZURE_OPENAI_ENDPOINT = os.environ["AZURE_OPENAI_ENDPOINT"] # Azure OpenAI endpoint
    AZURE_OPENAI_EMBEDDING_DEPLOYMENT = os.environ["AZURE_OPENAI_EMBEDDING_DEPLOYMENT"] # Azure OpenAI embedding deployment
    {{/useAzureOpenAI}}
    {{#useOpenAI}}
    OPENAI_API_KEY = os.environ["OPENAI_API_KEY"] # OpenAI API key
    OPENAI_MODEL_NAME='gpt-3.5-turbo' # OpenAI model name. You can use any other model name from OpenAI.
    OPENAI_EMBEDDING_DEPLOYMENT='text-embedding-ada-002' # OpenAI embedding model. You can use any other embedding model from OpenAI.
    {{/useOpenAI}}
    AZURE_SEARCH_KEY = os.environ["AZURE_SEARCH_KEY"] # Azure Search key
    AZURE_SEARCH_ENDPOINT = os.environ["AZURE_SEARCH_ENDPOINT"] # Azure Search endpoint
    
{{/useFoundryProject}}
{{#useFoundryProject}}
import os
import re

from azure.ai.projects.aio import AIProjectClient
from azure.identity.aio import AzureCliCredential, ManagedIdentityCredential, get_bearer_token_provider
from dotenv import load_dotenv
from openai import AsyncOpenAI

load_dotenv()


class Config:
    PORT = 3978
    APP_ID = os.environ.get("CLIENT_ID", "")
    APP_PASSWORD = os.environ.get("CLIENT_SECRET", "")
    APP_TYPE = os.environ.get("BOT_TYPE", "")
    APP_TENANTID = os.environ.get("TENANT_ID", "")
    FOUNDRY_PROJECT_ENDPOINT = os.environ["FOUNDRY_PROJECT_ENDPOINT"]
    FOUNDRY_MODEL_DEPLOYMENT_NAME = os.environ["FOUNDRY_MODEL_DEPLOYMENT_NAME"]
    FOUNDRY_EMBEDDING_DEPLOYMENT_NAME = os.environ["FOUNDRY_EMBEDDING_DEPLOYMENT_NAME"]
    AZURE_SEARCH_KEY = os.environ["AZURE_SEARCH_KEY"]
    AZURE_SEARCH_ENDPOINT = os.environ["AZURE_SEARCH_ENDPOINT"]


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


async def create_foundry_response(*, input, instructions, previous_response_id=None):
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
        if previous_response_id is not None:
            options["previous_response_id"] = previous_response_id
        return await client.responses.create(**options)


def foundry_embedding_endpoint():
    # Project endpoints do not route embeddings; restrict inference to the same account.
    match = re.fullmatch(
        r"https://([A-Za-z0-9-]+)\.services\.ai\.azure\.com/api/projects/[^/?#]+/?",
        Config.FOUNDRY_PROJECT_ENDPOINT,
    )
    if not match:
        raise ValueError("A valid Foundry project endpoint is required for same-account embeddings.")
    return f"https://{match.group(1)}.openai.azure.com/openai/v1/"


async def get_foundry_embedding(text):
    async with (
        create_foundry_credential() as credential,
        AsyncOpenAI(
            base_url=foundry_embedding_endpoint(),
            api_key=get_bearer_token_provider(credential, "https://ai.azure.com/.default"),
        ) as client,
    ):
        result = await client.embeddings.create(
            model=Config.FOUNDRY_EMBEDDING_DEPLOYMENT_NAME, input=text
        )
        if not result.data:
            raise ValueError("The embedding deployment returned no vector.")
        return result.data[0].embedding
{{/useFoundryProject}}
