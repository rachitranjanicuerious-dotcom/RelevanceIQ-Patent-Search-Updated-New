from dotenv import load_dotenv
import os
from langchain_openai import ChatOpenAI
# from langchain_huggingface import ChatHuggingFace, HuggingFaceEndpoint
from langchain_google_genai import ChatGoogleGenerativeAI

# Load environment variables
load_dotenv()

OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")

# GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

openai_llm = ChatOpenAI(
    model="gpt-5.4-mini",
    temperature=0,
    seed=42,
    api_key=OPENAI_API_KEY
)

# gemini_llm = ChatGoogleGenerativeAI(
#     model="gemini-3.8-flash",
#     temperature=0,
#     seed= 42,
#     google_api_key=GEMINI_API_KEY
# )

# Select the model to use
llm = openai_llm
# llm = gemini_llm
