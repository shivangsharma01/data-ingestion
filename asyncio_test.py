import os
import asyncio
from openai import AsyncAzureOpenAI
from dotenv import load_dotenv

load_dotenv()

async def get_azure_completion(prompt):
    client = AsyncAzureOpenAI(
        azure_endpoint= "http://20.235.241.121:8001",
        api_key= os.getenv("OPENAI_API_KEY"),
        api_version= "2025-01-01-preview"
    )
    deployment_name = "gpt-4.1-mini"
    
    try:
        completion = await client.chat.completions.create(
            model=deployment_name,
            messages=[
                {"role": "user", "content": prompt}
            ]
        )
        return completion.choices[0].message.content
    except Exception as e:
        print(f"An error occurred: {e}")
        return None

async def main():
    prompts = [
        "What are the benefits of async in Python?",
        "Write a 50-word story about a space pirate.",
        "Give me a quick recipe for tomato soup."
    ]
    
    tasks = [get_azure_completion(prompt) for prompt in prompts]
    
    responses = await asyncio.gather(*tasks)
    
    for i, response in enumerate(responses):
        if response:
            print(f"--- Response for Prompt {i+1} ---")
            print(response)
            print("-" * 20)

if __name__ == "__main__":
    asyncio.run(main())