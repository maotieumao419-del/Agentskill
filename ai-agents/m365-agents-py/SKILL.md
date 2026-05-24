---
name: m365-agents-py
description: Microsoft 365 Agents SDK for Python.
risk: unknown
source: community
date_added: '2026-05-22'
---

# Microsoft 365 Agents SDK (Python)

Build enterprise agents for Microsoft 365, Teams, and Copilot Studio using the Microsoft 365 Agents SDK with aiohttp hosting, AgentApplication routing, streaming responses, and Copilot Studio client integrations in Python.

## Before implementation
- Confirm that you are using python 3.10 or later (3.11+ recommended).
- Ensure you import using the correct underscore namespace `microsoft_agents` instead of `microsoft.agents`.
- Verify package versions on PyPI before wiring up samples or templates.

## Installation

```bash
pip install microsoft-agents-hosting-core microsoft-agents-hosting-aiohttp microsoft-agents-activity microsoft-agents-copilotstudio-client
```

## Environment Variables

```bash
PORT=3978
AZURE_RESOURCE_NAME=<azure-openai-resource>
AZURE_API_KEY=<azure-openai-key>
AZURE_OPENAI_DEPLOYMENT_NAME=gpt-4o-mini

TENANT_ID=<tenant-id>
CLIENT_ID=<client-id>
CLIENT_SECRET=<client-secret>

COPILOT_ENVIRONMENT_ID=<environment-id>
COPILOT_SCHEMA_NAME=<schema-name>
COPILOT_CLIENT_ID=<copilot-app-client-id>
COPILOT_BEARER_TOKEN=<copilot-jwt>
```

## Core Workflow: aiohttp-hosted AgentApplication

```python
from os import environ
from microsoft_agents.activity import load_configuration_from_env
from microsoft_agents.hosting.core import (
    AgentApplication, 
    TurnContext, 
    TurnState, 
    MemoryStorage, 
    CloudAdapter, 
    Authorization,
    MsalConnectionManager
)
from microsoft_agents.hosting.aiohttp import start_server

# 1. Load configuration and initialize dependencies
agents_sdk_config = load_configuration_from_env(environ)
STORAGE = MemoryStorage()
CONNECTION_MANAGER = MsalConnectionManager(**agents_sdk_config)
ADAPTER = CloudAdapter(connection_manager=CONNECTION_MANAGER)
AUTHORIZATION = Authorization(STORAGE, CONNECTION_MANAGER, **agents_sdk_config)

# 2. Initialize AgentApplication
AGENT_APP = AgentApplication[TurnState](
    storage=STORAGE,
    adapter=ADAPTER,
    authorization=AUTHORIZATION,
    **agents_sdk_config
)

# 3. Define a handler using the fluent decorator
@AGENT_APP.activity("message")
async def on_message(context: TurnContext, state: TurnState):
    await context.send_activity(f"Echo: {context.activity.text}")

# 4. Start the server
if __name__ == "__main__":
    start_server(
        agent_application=AGENT_APP,
        auth_configuration=CONNECTION_MANAGER.get_default_connection_configuration(),
    )
```

## Streaming responses with Azure OpenAI (Python)

```python
import os
from openai import AsyncAzureOpenAI
from microsoft_agents.hosting.core import AgentApplication, TurnContext, TurnState
from microsoft_agents.hosting.aiohttp import start_server

AGENT_APP = AgentApplication[TurnState]()

client = AsyncAzureOpenAI(
    azure_endpoint=f"https://{os.environ['AZURE_RESOURCE_NAME']}.openai.azure.com/",
    api_key=os.environ["AZURE_API_KEY"],
    api_version="2024-02-15-preview"
)

@AGENT_APP.activity("message")
async def on_message(context: TurnContext, state: TurnState):
    if context.activity.text == "poem":
        # Enable streaming settings
        context.streaming_response.set_feedback_loop(True)
        context.streaming_response.set_generated_by_ai_label(True)
        
        await context.streaming_response.queue_informative_update("starting a poem...")
        
        try:
            response = await client.chat.completions.create(
                model=os.environ.get("AZURE_OPENAI_DEPLOYMENT_NAME", "gpt-4o-mini"),
                messages=[
                    {"role": "system", "content": "You are a creative assistant."},
                    {"role": "user", "content": "Write a poem about Apollo."}
                ],
                stream=True
            )
            
            async for chunk in response:
                if chunk.choices and chunk.choices[0].delta.content:
                    await context.streaming_response.queue_text_chunk(chunk.choices[0].delta.content)
                    
        finally:
            await context.streaming_response.end_stream()
```

## Invoke activity handling

```python
from microsoft_agents.activity import Activity, ActivityTypes
from microsoft_agents.hosting.core import AgentApplication, TurnContext, TurnState

AGENT_APP = AgentApplication[TurnState]()

@AGENT_APP.activity("invoke")
async def on_invoke(context: TurnContext, state: TurnState):
    invoke_response = Activity(
        type=ActivityTypes.InvokeResponse,
        value={"status": 200}
    )
    await context.send_activity(invoke_response)
    await context.send_activity("Thanks for submitting your feedback.")
```

## Copilot Studio client connection (Python)

```python
import os
from microsoft_agents_copilotstudio_client import CopilotStudioClient

settings = {
    "environment_id": os.environ["COPILOT_ENVIRONMENT_ID"],
    "schema_name": os.environ["COPILOT_SCHEMA_NAME"],
    "client_id": os.environ["COPILOT_CLIENT_ID"],
}

async def token_provider() -> str:
    return os.environ["COPILOT_BEARER_TOKEN"]

client = CopilotStudioClient(settings, token_provider)

# Start conversation and ask a question
conversation = await client.start_conversation_async()
reply = await client.ask_question_async("Hello!", conversation.id)
print(reply)
```

## Best Practices

1. Use AgentApplication for routing and decorator-based handlers to keep logic structured.
2. Prefer streaming_response for LLM-based output generation and ensure `end_stream()` is called in a `finally` block.
3. Keep all credentials out of source code, sourcing them from environment variables via MSAL.
4. Always use correct import path namespace using underscores: `microsoft_agents` (Python) instead of `microsoft.agents`.

## Reference Links

| Resource | URL |
| --- | --- |
| Microsoft 365 Agents SDK | https://learn.microsoft.com/en-us/microsoft-365/agents-sdk/ |
| GitHub Repository | https://github.com/microsoft/Agents-for-python |
| PyPI Package | https://pypi.org/project/microsoft-agents-hosting-core/ |

## When to Use
This skill is applicable to execute the workflow or actions described in the overview when building or integrating Python-based Microsoft 365 Agents.

## Limitations
- Use this skill only when the task clearly matches the scope described above.
- Do not treat the output as a substitute for environment-specific validation, testing, or expert review.
