import os
from dotenv import load_dotenv
from openai import AzureOpenAI

# Load environment variables from the local .env file into os.environ
load_dotenv()

# Initialize the Azure OpenAI client using Cybersteps endpoint and API key
client = AzureOpenAI(
    azure_endpoint=os.getenv("AZURE_OPENAI_ENDPOINT"),
    api_key=os.getenv("AZURE_OPENAI_API_KEY"),
    api_version="2024-08-01-preview"
)

# Initialize conversation history with a high-priority system instruction
messages = [
    {
        "role": "system",
        "content": "You are a senior Entra ID Security Auditor. Be concise, technical, and precise."
    }
]

print("Chat started! Type 'exit' to quit.\n")

# Start an infinite interactive chat loop
while True:
    user_input = input("You > ").strip()
    if user_input.lower() in ("exit", "quit"):
        break
    if not user_input:
        continue

    # 1. Append the user's new question to the conversation history
    messages.append({"role": "user", "content": user_input})

    # 2. Send the entire history to our deployed gpt-4o model
    response = client.chat.completions.create(
        model=os.getenv("AZURE_OPENAI_DEPLOYMENT"),
        messages=messages
    )

    # 3. Extract the text reply from the first completion choice
    reply = response.choices[0].message.content
    print(f"\nAI > {reply}\n")

    # 4. Append the assistant's reply so the model remembers context on the next turn
    messages.append({"role": "assistant", "content": reply})
