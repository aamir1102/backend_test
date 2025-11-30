import os
import base64
import requests
import tempfile
from bs4 import BeautifulSoup
import PyPDF2
import docx2txt
from pptx import Presentation
import networkx as nx
from gtts import gTTS
from io import BytesIO

from pptx import Presentation
from langchain_core.documents import Document
from dotenv import load_dotenv
import os
from langchain_google_genai import ChatGoogleGenerativeAI , GoogleGenerativeAIEmbeddings
from langchain_community.vectorstores import Chroma
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_community.tools.tavily_search import TavilySearchResults
from langchain_core.messages import HumanMessage
# from langchain.embeddings import OpenAIEmbeddings

# Global variable to store the vector database
vector_db = None

load_dotenv()

embeddings = GoogleGenerativeAIEmbeddings(model="models/text-embedding-004")
llm = ChatGoogleGenerativeAI(model="models/gemini-2.5-flash")



def extract_ppt(file_path):
    """
    Extract text from a PowerPoint presentation file and return as LangChain Documents.
    
    Args:
        file_path (str): Path to the PowerPoint (.pptx) file
        
    Returns:
        list: List of LangChain Document objects, one per slide
    """
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from langchain_core.documents import Document
    import os
    
    prs = Presentation(file_path)
    docs = []
    
    for slide_index, slide in enumerate(prs.slides, 1):
        slide_text = ""
        
        # Process all shapes in the slide
        for shape in slide.shapes:
            # Handle text in shapes
            if hasattr(shape, "text") and shape.text.strip():
                slide_text += " " + shape.text.strip()
            
            # Handle grouped shapes
            elif shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                for s in shape.shapes:
                    if hasattr(s, "text") and s.text.strip():
                        slide_text += " " + s.text.strip()
            
            # Handle tables
            elif shape.shape_type == MSO_SHAPE_TYPE.TABLE:
                for row in shape.table.rows:
                    row_text = []
                    for cell in row.cells:
                        if cell.text.strip():
                            row_text.append(cell.text.strip())
                    if row_text:
                        slide_text += "\n" + " | ".join(row_text)
        
        # Create document with metadata
        if slide_text.strip():
            metadata = {
                "source": os.path.abspath(file_path),
                "page": slide_index,
                "title": f"Slide {slide_index}"
            }
            docs.append(Document(page_content=slide_text.strip(), metadata=metadata))
    
    print(docs)
    
    return docs

    # return langchain_documents

from langchain_community.document_loaders import Docx2txtLoader

def extract_word(file_path):
    loader = Docx2txtLoader(file_path)
    word_documents = loader.load()
    
    return word_documents

from langchain_community.document_loaders import PyPDFLoader

def extract_pdf(file_path):
    loader=PyPDFLoader(file_path)
    docs = loader.load()
    print(docs)
def image_to_base64(image_path):
    with open(image_path, "rb") as img_file:
        return base64.b64encode(img_file.read()).decode('utf-8')

def extract_text_from_file(file):
    """Extract text from various file types including PDF, DOCX, PPTX, and images."""
    documents = []
    file_extension = file.name.split('.')[-1].lower()
    
    try:
        # Create a temporary file to save the uploaded file content
        with tempfile.NamedTemporaryFile(delete=False, suffix=f".{file_extension}") as tmp_file:
            # Write the uploaded file's content to the temporary file
            tmp_file.write(file.getvalue())
            tmp_file_path = tmp_file.name
        
        try:
            if file_extension == 'pdf':
                documents = PyPDFLoader(tmp_file_path).load()
                # Update metadata to use original filename
                for doc in documents:
                    doc.metadata['source'] = file.name
                
            elif file_extension == 'docx':
                documents = extract_word(tmp_file_path)
                # Update metadata to use original filename
                for doc in documents:
                    doc.metadata['source'] = file.name
                
            elif file_extension in ['pptx', 'ppt']:
                documents = extract_ppt(tmp_file_path)
                # Update metadata to use original filename
                for doc in documents:
                    doc.metadata['source'] = file.name
                        
            elif file_extension in ['jpg', 'jpeg', 'png']:
                # For images, we'll just store the filename for now
                # In a real RAG system, you'd use OCR or a vision model here
                doc = Document(
                    page_content=f"[Image: {file.name}]",
                    metadata={"source": file.name, "type": "image"}
                )
                documents.append(doc)
                
        finally:
            # Clean up the temporary file
            try:
                os.unlink(tmp_file_path)
            except:
                pass
                
    except Exception as e:
        raise Exception(f"Error processing {file.name}: {str(e)}")
        
    return documents

from langchain_community.document_loaders import WebBaseLoader
from langchain_core.prompts import PromptTemplate
from langchain_core.output_parsers import StrOutputParser
from langchain_core.runnables import RunnableLambda
import bs4

def extract_text_from_url(url):
    """
    Extract text content from a given URL using WebBaseLoader.
    
    Args:
        url (str): The URL to extract text from
        
    Returns:
        list: List of Document objects containing the extracted text
        
    Raises:
        Exception: If there's an error loading or processing the URL
    """
    try:
        # Validate URL format
        if not url.startswith(('http://', 'https://')):
            url = f'https://{url}'
            
        # Configure WebBaseLoader with custom settings
        loader = WebBaseLoader(
            web_path=url,
            # Add any additional configuration here if needed
            # e.g., continue_on_failure=True,
            #       requests_per_second=2,
        )
        
        # Load and return documents
        return loader.load()
        
    except Exception as e:
        raise Exception(f"Error processing URL {url}: {str(e)}")

import os

from dotenv import load_dotenv
from hdbcli import dbapi

import os
from dotenv import load_dotenv
from hdbcli import dbapi

# LangChain-related imports
# from langchain_openai import OpenAIEmbeddings
from langchain_core.documents import Document
from langchain_text_splitters import RecursiveCharacterTextSplitter
from langchain_community.document_loaders import TextLoader
from langchain_hana import HanaDB

from llm_commons.langchain.proxy import init_llm
from langchain.schema.messages import HumanMessage
from gen_ai_hub.proxy.langchain.openai import init_chat_model as init_openai_chat_model
from llm_commons.proxy.base import get_proxy_client
from llm_commons.proxy.openai import OpenAI
from llm_commons.langchain.proxy import init_embedding_model, init_llm
import os
from gen_ai_hub.proxy.langchain.google_vertexai import init_chat_model as init_google_chat_model
from langchain_hana import HanaDB
from dotenv import load_dotenv
def process_documents(uploaded_files, website_urls=None):
    """
    Process all uploaded files and website URLs to create a vector database.
    
    Args:
        uploaded_files: List of uploaded file objects
        website_urls: List of website URLs (optional)
        
    Returns:
        tuple: (success: bool, message: str, db: Chroma)
    """
    
    load_dotenv()
    connection = dbapi.connect(
        address="",
        port="",                       
        user="",
        password="",
        encrypt=True,                   
        sslValidateCertificate=False,  
        autocommit=True,
    )
    
    base_url = ""
    auth_url = ""
    proxy_client = get_proxy_client(
        proxy_version="gen-ai-hub",
        base_url=base_url,
        auth_url=auth_url,
        client_id="",
        client_secret="",
    )


    embeddings = init_embedding_model("text-embedding-ada-002", proxy_client=proxy_client)
    
    
    try:
        all_documents = []
        
        # Process uploaded files
        for file in uploaded_files:
            try:
                docs = extract_text_from_file(file)
                if docs:
                    all_documents.extend(docs)
            except Exception as e:
                print(f"Error processing file {file.name}: {str(e)}")
                continue
        
        # Process website URLs
        if website_urls:
            for url in website_urls:
                try:
                    docs = extract_text_from_url(url)
                    if docs:
                        all_documents.extend(docs)
                except Exception as e:
                    print(f"Error processing URL {url}: {str(e)}")
                    continue
        
        if not all_documents:
            return False, "No valid documents or text content found to process.", None
        
        # Split documents into chunks
        text_splitter = RecursiveCharacterTextSplitter(
            chunk_size=1000,
            chunk_overlap=200,
            length_function=len,
            is_separator_regex=False,
        )
        chunks = text_splitter.split_documents(all_documents)
        
        # Create in-memory vector store
        global vector_db
        vector_db = HanaDB(
            embedding=embeddings, connection=connection, table_name="VECTOR_EMBEDDINGS"
        )
        
        vector_db.add_documents(chunks)
        
        return True, f"Successfully processed {len(chunks)} document chunks.", vector_db
        
    except Exception as e:
        return False, f"Error processing documents: {str(e)}", None



def generate_knowledge_graph(texts):
    """Generate a knowledge graph from the provided texts."""
    # Simple keyword extraction and relationship mapping
    # In a real implementation, you'd use NLP techniques
    G = nx.Graph()
    
    # Add nodes and edges based on co-occurrence
    for i, text in enumerate(texts):
        # Simple tokenization (in reality, use NLP for better results)
        words = [word.lower() for word in text.split() if len(word) > 3][:20]  # Limit words for demo
        
        # Add nodes
        for word in words:
            if word not in G:
                G.add_node(word, title=word, group=1)
        
        # Add edges between co-occurring words
        for j in range(len(words)):
            for k in range(j + 1, len(words)):
                if G.has_edge(words[j], words[k]):
                    G[words[j]][words[k]]['weight'] += 1
                else:
                    G.add_edge(words[j], words[k], weight=1)
    
    return G

def text_to_speech(text, max_retries=2):
    """
    Convert text to speech and return the audio data as base64.
    
    Args:
        text (str): The text to convert to speech
        max_retries (int): Number of retry attempts if the request fails
        
    Returns:
        str: Base64 encoded audio data or None if conversion fails
    """
    if not text or not text.strip():
        print("Error: Empty or invalid text provided for speech synthesis")
        return None
    
    # Truncate very long text to avoid API issues
    if len(text) > 5000:
        text = text[:5000] + "... [text truncated]"
    
    # Try multiple times in case of temporary network issues
    for attempt in range(max_retries + 1):
        try:
            print(f"Attempt {attempt + 1}: Generating speech for text (first 100 chars): {text[:100]}...")
            
            # Try with a timeout to prevent hanging
            tts = gTTS(text=text, lang='en', slow=False)
            
            # Use a buffer to store the audio data
            audio_buffer = BytesIO()
            tts.write_to_fp(audio_buffer)
            audio_buffer.seek(0)
            audio_data = audio_buffer.read()
            
            if not audio_data:
                print("Error: No audio data was generated")
                continue  # Try again if no data
                
            audio_base64 = base64.b64encode(audio_data).decode('utf-8')
            print(f"Successfully generated audio (base64 length: {len(audio_base64)})")
            return audio_base64
            
        except Exception as e:
            error_msg = f"Attempt {attempt + 1} failed: {str(e)}"
            print(error_msg)
            
            # If we've exhausted all retries, try a fallback
            if attempt == max_retries:
                print("All attempts failed. Falling back to simple notification.")
                # Return None to indicate failure
                return None
                
            # Wait a bit before retrying
            import time
            time.sleep(1)
    
    return None

def summarize_documents(docs):
    """
    Summarize documents using a map-reduce approach.
    
    Args:
        docs: List of Document objects to be summarized
        
    Returns:
        str: A comprehensive summary of all documents
    """
    # 1. Split documents into chunks
    text_splitter = RecursiveCharacterTextSplitter(chunk_size=10000, chunk_overlap=500)
    chunks = text_splitter.split_documents(docs)
    
    # 2. Define the MAP Step
    map_prompt = PromptTemplate.from_template(
        "Write a concise summary of the following chunk of text:\n{context}\nCONCISE SUMMARY:"
    )
    map_chain = map_prompt | llm | StrOutputParser()
    
    # 3. Define the REDUCE Step
    reduce_prompt = PromptTemplate.from_template(
        "The following are concise summaries. Combine them into a single, comprehensive final summary:\n{context}\nFINAL SUMMARY:"
    )
    reduce_chain = reduce_prompt | llm | StrOutputParser()
    
    # 4. Map-Reduce Process
    # MAP: Apply the map_chain to every document chunk
    summaries = [map_chain.invoke({"context": chunk.page_content}) for chunk in chunks]
    
    # REDUCE: Combine all the summaries into a single string for the final prompt
    combined_summaries = "\n\n---\n\n".join(summaries)
    
    # FINAL REDUCE CALL
    final_summary = reduce_chain.invoke({"context": combined_summaries})
    
    return final_summary


def get_mock_response(user_input, db=None):
    """Generate a response using RAG with the vector database.
    
    Args:
        user_input (str): The user's query
        db: Optional vector database instance. If None, uses the global vector_db
        
    Returns:
        dict: Dictionary containing response text and sources
            {
                'response': str,  # The generated response
                'sources': list   # List of source documents with metadata
            }
    """
    try:
        # Get relevant documents from the database
        if db is None:
            from app import vector_db
            db = vector_db
            
        if db is None:
            return {
                'response': "I don't have any knowledge base to reference. Please upload some documents first.",
                'sources': []
            }
            
        # Get the most relevant documents
        docs = db.similarity_search(user_input, k=3)
        
        if not docs:
            return {
                'response': "I couldn't find any relevant information in the knowledge base to answer your question.",
                'sources': []
            }
            
        # Extract unique sources from documents
        sources = []
        seen_sources = set()
        
        for doc in docs:
            source = doc.metadata.get('source', 'Unknown Source')
            if source not in seen_sources:
                seen_sources.add(source)
                sources.append({
                    'source': source,
                    'page_content': doc.page_content[:200] + '...' if len(doc.page_content) > 200 else doc.page_content
                })
        
        # Format the context from the documents
        context = "\n\n".join([f"Document {i+1}:\n{doc.page_content}" for i, doc in enumerate(docs)])
        
        # Create a prompt template
        template = """Use the following pieces of context to answer the question at the end. 
        If you don't know the answer, just say that you don't know, don't try to make up an answer.
        
        {context}
        
        Question: {question}
        
        helpful Answer:"""
        
        # Generate response using the LLM
        from langchain_core.prompts import PromptTemplate
        # from langchain_openai import ChatOpenAI
        
        prompt = PromptTemplate(template=template, input_variables=["context", "question"])
        embeddings = GoogleGenerativeAIEmbeddings(model="models/text-embedding-004")
        llm = ChatGoogleGenerativeAI(model="models/gemini-2.5-flash")
        
        chain = prompt | llm
        
        # Generate the response
        response = chain.invoke({"context": context, "question": user_input})
        
        return {
            'response': response.content,
            'sources': sources
        }
        
    except Exception as e:
        error_msg = f"Error generating response: {str(e)}"
        print(error_msg)  # Log the error for debugging
        return "I encountered an error while processing your request. Please try again later."
    
from langchain_tavily import TavilySearch
def get_tavily_search_response(user_query, return_urls_only=False):
    """
    Generate a response using Tavily search tool and LLM with LCEL.
    
    Args:
        user_query (str): The user's search query
        return_urls_only (bool): If True, returns only the list of URLs from search results
        
    Returns:
        If return_urls_only is True: List of URLs from search results
        Else: dict: {'response': str, 'sources': list} - Generated response and source URLs
    """
    try:
        # Initialize Tavily search tool
        tavily_tool = TavilySearch(
            max_results=3,
            search_depth="advanced",
            include_answer=True,
            include_raw_content=False,
            include_images=False
        )
        
        # Get search results from Tavily
        print(f"Searching for: {user_query}")
        search_results = tavily_tool.invoke({"query": user_query})
        print(search_results)
        
        # Format search results into a readable context
        if not search_results:
            return [] if return_urls_only else "I couldn't find any relevant information from the web. Please try rephrasing your query."
        
        # Extract URLs from search results
        # Check if we have a 'results' key in the response
        results = search_results.get('results', []) if isinstance(search_results, dict) else search_results
        urls = [result.get('url', '') for result in results if isinstance(result, dict) and result.get('url')]
        
        print(f"Extracted URLs: {urls}")
        
        if return_urls_only:
            return urls
            
        # Bind the tool to the LLM
        llm_with_tools = llm.bind_tools([tavily_tool])
        
        # Format results for the response
        context_parts = []
        for idx, result in enumerate(results, 1):
            if isinstance(result, dict):
                title = result.get('title', 'No title')
                url = result.get('url', '')
                content = result.get('content', result.get('snippet', 'No content'))
                context_parts.append(f"{idx}. {title}\n{content}\nSource: {url}\n")
        
        search_context = "\n".join(context_parts)
        
        # Create a prompt template for generating response using LCEL
        prompt_template = """You are a helpful AI assistant with access to web search results. 
Use the following search results to provide a comprehensive and accurate answer to the user's question.
Cite the sources when relevant.

Search Results:
{search_context}

User Question: {user_query}

Provide a detailed and well-structured answer based on the search results above:"""
        
        prompt = PromptTemplate(
            template=prompt_template,
            input_variables=["search_context", "user_query"]
        )
        
        # Create the LCEL chain
        chain = (
            {"search_context": lambda x: search_context, "user_query": lambda x: x}
            | prompt
            | llm
            | StrOutputParser()
        )
        
        # Generate the final response
        response = chain.invoke(user_query)
        
        # Return both the response and the source URLs
        return {
            'response': response,
            'sources': urls
        }
        
    except Exception as e:
        error_msg = f"Error with Tavily search: {str(e)}"
        print(error_msg)
        return f"I encountered an error while searching the web: {str(e)}. Please try again later."

import asyncio
import base64
import pandas as pd
from IPython.display import display, HTML
from langchain_mcp_adapters.client import MultiServerMCPClient
from langchain_classic.agents import AgentExecutor, create_react_agent, create_tool_calling_agent
from langchain_classic import hub
from langchain_openai import ChatOpenAI
async def get_leanix_response(user_query, leanix_data=None):
    try:
        lx_api_token_base64 = base64.b64encode(
            f"apitoken:{LEANIX_API_TOKEN}".encode()
        ).decode()
        client = MultiServerMCPClient(
            {
                "LeanIX MCP Remote": {
                    "transport": "streamable_http",
                    "url": "https://sap.leanix.net/services/mcp-server/v1/mcp",
                    "headers": {"Authorization": f"Basic {lx_api_token_base64}"},
                }
                # Add more servers as needed
            }
        )
        tools = await client.get_tools()
        
        # Log available tools for debugging
        tool_data = [{
            'Name': tool.name,
            'Description': tool.description
        } for tool in tools]
        
        print("Available tools:", tool_data)
        
        prompt = hub.pull("hwchase17/react")
        llm = ChatGoogleGenerativeAI(model="models/gemini-2.5-flash")

        # Create the Agent
        agent = create_react_agent(llm=llm, tools=tools, prompt=prompt)

        # Create the Agent Executor
        agent_executor = AgentExecutor(
            agent=agent, 
            tools=tools, 
            verbose=True,
            handle_parsing_errors=True
        )

        # Use the user's query instead of a hardcoded question
        response = await agent_executor.ainvoke({"input": user_query})

        print("\n--- Final Answer ---")
        print(response["output"])
        
        # Return in the expected format
        return {
            'response': response["output"],
            'sources': ['LeanIX'],
            'status': 'success'
        }
        
    except Exception as e:
        print(f"Error in get_leanix_response: {str(e)}")
        return {
            'response': f"Error processing request: {str(e)}",
            'status': 'error'
        }
        
        
    # prompt = ChatPromptTemplate.from_messages([
    #     ("system", 
    #     "You are an expert LeanIX assistant. Use MCP tools to retrieve fact sheet data. "
    #     "Prefer 'search_fact_sheet_by_name' for application queries."
    #     ),
    #     ("human", "{input}"),
    #     ("placeholder", "{agent_scratchpad}")
    # ])

    # # Correct agent creation
    # agent = create_tool_calling_agent(llm, tools, prompt)

    # # Correct executor — NOT the classic one
    # agent_executor = AgentExecutor(
    #     agent=agent,
    #     tools=tools,
    #     verbose=True
    # )
        
    # question = "Can you get me all related details on application splunk enterprise and cast.ai ?"
    # response = await agent_executor.ainvoke({"input": question})

    # print("\n--- Final Answer ---")
    # print(response["output"])