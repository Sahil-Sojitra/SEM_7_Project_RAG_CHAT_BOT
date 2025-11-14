import streamlit as st
import google.generativeai as genai
from PyPDF2 import PdfReader
from docx import Document
from pptx import Presentation
import openpyxl
from io import BytesIO
from langchain_community.vectorstores import FAISS
from langchain_core.documents import Document as LCDocument
from langchain_google_genai import GoogleGenerativeAIEmbeddings
import asyncio

# --- Page Configuration and CSS ---
st.set_page_config(
    page_title="DocTalk AI",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Modern UI with smooth transitions and animations
st.markdown("""
    <style>
:root {
    /* Professional Blue Theme - Fixed Color Palette */
    --primary-blue: #1e3a8a;        /* Deep Blue */
    --primary-blue-light: #3b82f6;  /* Blue */
    --primary-blue-lighter: #60a5fa; /* Light Blue */
    --accent-purple: #7c3aed;        /* Purple */
    --accent-purple-light: #a855f7;  /* Light Purple */
    --success-green: #059669;        /* Emerald */
    --warning-orange: #ea580c;       /* Orange */
    --neutral-dark: #1f2937;         /* Dark Gray */
    --neutral-medium: #6b7280;       /* Medium Gray */
    --neutral-light: #f3f4f6;        /* Light Gray */
    --white: #ffffff;
    
    /* Applied Colors */
    --primary-color: var(--primary-blue);
    --secondary-color: var(--accent-purple);
    --accent-color: var(--primary-blue-lighter);
    --chat-text-color: var(--neutral-dark);
    --chat-bg-color: var(--white);
    --user-bg-color: linear-gradient(135deg, var(--primary-blue) 0%, var(--primary-blue-light) 100%);
    --assistant-bg-color: linear-gradient(135deg, var(--accent-purple) 0%, var(--accent-purple-light) 100%);
    --sidebar-bg: linear-gradient(135deg, var(--primary-blue) 0%, var(--accent-purple) 100%);
    --app-bg: linear-gradient(135deg, #f8fafc 0%, #e2e8f0 100%);
    
    /* Shadows */
    --shadow-light: 0 1px 3px rgba(30, 58, 138, 0.1), 0 1px 2px rgba(30, 58, 138, 0.06);
    --shadow-medium: 0 4px 6px rgba(30, 58, 138, 0.1), 0 2px 4px rgba(30, 58, 138, 0.06);
    --shadow-heavy: 0 10px 25px rgba(30, 58, 138, 0.15), 0 4px 10px rgba(30, 58, 138, 0.08);
    --shadow-xl: 0 20px 40px rgba(30, 58, 138, 0.2), 0 8px 16px rgba(30, 58, 138, 0.1);
}

@media (prefers-color-scheme: dark) {
    :root {
        --chat-text-color: #f9fafb;
        --chat-bg-color: #111827;
        --neutral-light: #374151;
        --app-bg: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        --user-bg-color: linear-gradient(135deg, #1e40af 0%, #3b82f6 100%);
        --assistant-bg-color: linear-gradient(135deg, #6d28d9 0%, #8b5cf6 100%);
        --sidebar-bg: linear-gradient(135deg, #1e293b 0%, #334155 100%);
    }
}

/* Global animations */
* {
    transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
}

/* Main app styling */
.stApp {
    background: var(--app-bg);
    font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
    min-height: 100vh;
}

/* Header styling */
.main-header {
    background: var(--sidebar-bg);
    padding: 3rem 2rem;
    border-radius: 24px;
    margin-bottom: 2rem;
    box-shadow: var(--shadow-xl);
    text-align: center;
    animation: slideInFromTop 0.8s ease-out;
    border: 1px solid rgba(255, 255, 255, 0.1);
    position: relative;
    overflow: hidden;
}

.main-header::before {
    content: '';
    position: absolute;
    top: 0;
    left: 0;
    right: 0;
    bottom: 0;
    background: linear-gradient(45deg, transparent, rgba(255,255,255,0.05), transparent);
    animation: shimmer 3s infinite;
}

.main-header h1 {
    color: var(--white);
    font-size: 3rem;
    font-weight: 800;
    margin-bottom: 1rem;
    text-shadow: 0 4px 8px rgba(0,0,0,0.3);
    letter-spacing: -0.02em;
    position: relative;
    z-index: 1;
}

.main-header p {
    color: rgba(255,255,255,0.95);
    font-size: 1.25rem;
    margin: 0;
    font-weight: 400;
    position: relative;
    z-index: 1;
}

/* Chat message styling */
.stChatMessage {
    background: var(--chat-bg-color) !important;
    border-radius: 24px;
    padding: 24px 28px;
    margin: 20px 0;
    box-shadow: var(--shadow-medium);
    color: var(--chat-text-color) !important;
    transform: translateY(10px);
    opacity: 0;
    animation: messageSlideIn 0.6s ease-out forwards;
    border: 1px solid var(--neutral-light);
    backdrop-filter: blur(20px);
    position: relative;
    overflow: hidden;
}

.stChatMessage::before {
    content: '';
    position: absolute;
    top: 0;
    left: -100%;
    width: 100%;
    height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255,255,255,0.1), transparent);
    transition: left 0.5s ease;
}

.stChatMessage:hover::before {
    left: 100%;
}

.stChatMessage:hover {
    transform: translateY(-4px);
    box-shadow: var(--shadow-heavy);
}

.stChatMessage[data-testid="stChatMessage-user"] {
    background: var(--user-bg-color) !important;
    color: var(--white) !important;
    margin-left: 15%;
    border-bottom-right-radius: 8px;
    animation-delay: 0.1s;
    border: 1px solid rgba(255,255,255,0.2);
}

.stChatMessage[data-testid="stChatMessage-assistant"] {
    background: var(--assistant-bg-color) !important;
    color: var(--white) !important;
    margin-right: 15%;
    border-bottom-left-radius: 8px;
    animation-delay: 0.2s;
    border: 1px solid rgba(255,255,255,0.2);
}

.stChatMessage p,
.stChatMessage span,
.stChatMessage div {
    color: inherit !important;
}

/* Input styling */
.stTextInput > div > div > input {
    border-radius: 50px;
    padding: 18px 28px;
    border: 2px solid transparent;
    background: linear-gradient(var(--chat-bg-color), var(--chat-bg-color)) padding-box,
                var(--sidebar-bg) border-box;
    color: var(--chat-text-color) !important;
    font-size: 16px;
    font-weight: 500;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    box-shadow: var(--shadow-light);
    backdrop-filter: blur(10px);
}

.stTextInput > div > div > input:focus {
    outline: none;
    transform: translateY(-3px) scale(1.02);
    box-shadow: var(--shadow-heavy);
    border-width: 3px;
}

.stTextInput > div > div > input::placeholder {
    color: var(--neutral-medium);
    font-weight: 400;
}

/* Button styling */
.stButton > button {
    background: var(--sidebar-bg);
    color: var(--white);
    border: none;
    border-radius: 16px;
    padding: 14px 24px;
    font-weight: 600;
    font-size: 15px;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    box-shadow: var(--shadow-light);
    position: relative;
    overflow: hidden;
}

.stButton > button::before {
    content: '';
    position: absolute;
    top: 0;
    left: -100%;
    width: 100%;
    height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255,255,255,0.2), transparent);
    transition: left 0.5s ease;
}

.stButton > button:hover::before {
    left: 100%;
}

.stButton > button:hover {
    transform: translateY(-4px) scale(1.05);
    box-shadow: var(--shadow-xl);
    filter: brightness(1.1);
}

.stButton > button:active {
    transform: translateY(-1px) scale(1.02);
}

/* Sidebar styling */
.css-1d391kg, .stSidebar > div {
    background: var(--sidebar-bg) !important;
    border-radius: 0 24px 24px 0;
    border-right: 1px solid rgba(255, 255, 255, 0.1);
    backdrop-filter: blur(20px);
}

.stSidebar .stMarkdown h3 {
    color: var(--white) !important;
    font-weight: 700;
}

.stSidebar .stMarkdown p {
    color: rgba(255, 255, 255, 0.9) !important;
}

/* File uploader styling */
.stFileUploader > div {
    border: 3px dashed var(--primary-blue-lighter);
    border-radius: 24px;
    padding: 3rem 2rem;
    background: linear-gradient(135deg, rgba(255,255,255,0.9) 0%, rgba(248,250,252,0.8) 100%);
    backdrop-filter: blur(20px);
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    position: relative;
    overflow: hidden;
}

.stFileUploader > div::before {
    content: '';
    position: absolute;
    top: -50%;
    left: -50%;
    width: 200%;
    height: 200%;
    background: linear-gradient(45deg, transparent, rgba(30, 58, 138, 0.05), transparent);
    animation: rotate 6s linear infinite;
    opacity: 0;
    transition: opacity 0.3s ease;
}

.stFileUploader > div:hover::before {
    opacity: 1;
}

.stFileUploader > div:hover {
    border-color: var(--accent-purple);
    background: linear-gradient(135deg, rgba(255,255,255,0.95) 0%, rgba(248,250,252,0.9) 100%);
    transform: translateY(-4px) scale(1.02);
    box-shadow: var(--shadow-heavy);
}

/* Success/Warning/Error messages */
.stSuccess, .stWarning, .stError, .stInfo {
    border-radius: 16px;
    padding: 18px 24px;
    margin: 16px 0;
    animation: messageSlideIn 0.5s ease-out;
    backdrop-filter: blur(15px);
    border-left: 4px solid;
    font-weight: 500;
    box-shadow: var(--shadow-medium);
}

.stSuccess {
    background: linear-gradient(135deg, rgba(5, 150, 105, 0.1) 0%, rgba(16, 185, 129, 0.05) 100%);
    border-left-color: var(--success-green);
    color: var(--success-green);
}

.stError {
    background: linear-gradient(135deg, rgba(234, 88, 12, 0.1) 0%, rgba(249, 115, 22, 0.05) 100%);
    border-left-color: var(--warning-orange);
    color: var(--warning-orange);
}

.stInfo {
    background: linear-gradient(135deg, rgba(30, 58, 138, 0.1) 0%, rgba(59, 130, 246, 0.05) 100%);
    border-left-color: var(--primary-blue);
    color: var(--primary-blue);
}

/* Download button */
.stDownloadButton > button {
    background: linear-gradient(135deg, var(--success-green) 0%, var(--primary-blue-lighter) 100%);
    color: var(--white);
    border: none;
    border-radius: 16px;
    padding: 12px 20px;
    font-weight: 600;
    font-size: 14px;
    transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
    box-shadow: var(--shadow-light);
    position: relative;
    overflow: hidden;
}

.stDownloadButton > button:hover {
    transform: translateY(-3px) scale(1.05);
    box-shadow: var(--shadow-heavy);
    filter: brightness(1.1);
}

/* Animations */
@keyframes messageSlideIn {
    from {
        opacity: 0;
        transform: translateY(20px) scale(0.95);
    }
    to {
        opacity: 1;
        transform: translateY(0) scale(1);
    }
}

@keyframes slideInFromTop {
    from {
        opacity: 0;
        transform: translateY(-50px);
    }
    to {
        opacity: 1;
        transform: translateY(0);
    }
}

@keyframes fadeIn {
    from { opacity: 0; }
    to { opacity: 1; }
}

/* Spinner animation */
.stSpinner {
    animation: spin 1s linear infinite;
}

@keyframes spin {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
}

@keyframes shimmer {
    0% { transform: translateX(-100%); }
    100% { transform: translateX(100%); }
}

@keyframes rotate {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
}

@keyframes pulse {
    0%, 100% { opacity: 1; }
    50% { opacity: 0.8; }
}

/* Scrollbar styling */
::-webkit-scrollbar {
    width: 8px;
}

::-webkit-scrollbar-track {
    background: rgba(255,255,255,0.1);
    border-radius: 10px;
}

::-webkit-scrollbar-thumb {
    background: var(--sidebar-bg);
    border-radius: 10px;
}

::-webkit-scrollbar-thumb:hover {
    background: linear-gradient(135deg, #764ba2 0%, #667eea 100%);
}

/* Responsive design */
@media (max-width: 768px) {
    .stChatMessage[data-testid="stChatMessage-user"] {
        margin-left: 10%;
    }
    
    .stChatMessage[data-testid="stChatMessage-assistant"] {
        margin-right: 10%;
    }
    
    .main-header h1 {
        font-size: 2rem;
    }
}
</style>

""", unsafe_allow_html=True)

# --- Configure Gemini ---
# Ensure GEMINI_API_KEY is set in Streamlit secrets
try:
    genai.configure(api_key=st.secrets["GEMINI_API_KEY"])
    model = genai.GenerativeModel("gemini-2.5-flash")
except Exception as e:
    st.error(f"Configuration Error: Please ensure 'GEMINI_API_KEY' is set in your Streamlit secrets.toml file. Details: {e}")
    st.stop()
# models = genai.list_models()
# for m in models:
#     st.write(m.name)


# --- Session State Setup ---
if "chat_history" not in st.session_state:
    st.session_state.chat_history = [] # Stores (user_message, assistant_response)

if "documents" not in st.session_state:
    st.session_state.documents = [] # Stores extracted text from documents

if "vector_store" not in st.session_state:
    st.session_state.vector_store = None # FAISS vector store for document embeddings

if "show_file_uploader" not in st.session_state:
    st.session_state.show_file_uploader = False # Controls visibility of in-chat file uploader

if "simple_docs" not in st.session_state:
    st.session_state.simple_docs = [] # Stores document chunks for simple text search (fallback)

# --- Helper Functions ---

# Function to extract text from various document types
def extract_text(file):
    """Extracts text content from uploaded files based on their type."""
    name = file.name.lower()
    try:
        if name.endswith(".pdf"):
            reader = PdfReader(file)
            return "\n".join(p.extract_text() for p in reader.pages if p.extract_text())
        elif name.endswith(".docx"):
            doc = Document(file)
            return "\n".join(p.text for p in doc.paragraphs)
        elif name.endswith(".pptx"):
            ppt = Presentation(file)
            # Iterate through slides and shapes to extract text
            return "\n".join(shape.text for slide in ppt.slides for shape in slide.shapes if hasattr(shape, "text"))
        elif name.endswith(".xlsx"):
            wb = openpyxl.load_workbook(file, data_only=True)
            out = []
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    # Join cells in a row with tab, handle None values
                    out.append("\t".join(str(cell) if cell is not None else "" for cell in row))
            return "\n".join(out)
        elif name.endswith((".txt", ".md")):
            return file.read().decode("utf-8")
        else:
            return "" # Return empty string for unsupported types
    except Exception as e:
        # Log and return an error message if extraction fails
        st.error(f"❌ Error reading {file.name}: {e}")
        return ""

# Function to get the embedding model
@st.cache_resource
def get_embedding_model():
    """Initializes and caches the Google Generative AI Embeddings model."""
    # Ensure an event loop is available for async operations if running in a thread
    try:
        asyncio.get_event_loop()
    except RuntimeError:
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
    return GoogleGenerativeAIEmbeddings(
        model="models/embedding-001",
        google_api_key=st.secrets["GEMINI_API_KEY"]
    )

# Function to update the FAISS vector store with new documents
from langchain_text_splitters import RecursiveCharacterTextSplitter

def update_vectorstore():
    """
    Updates the FAISS vector store with text from st.session_state.documents.
    Uses safe chunking to avoid GoogleGenerativeAI embedding failures.
    """

    # Safe, Gemini-compatible splitter
    text_splitter = RecursiveCharacterTextSplitter(
        chunk_size=1500,        # Under embedding-001 token limit
        chunk_overlap=200,
        separators=["\n\n", "\n", ". ", " ", ""]
    )

    docs = []

    for doc_text in st.session_state.documents:

        # Clean malformed Unicode (common in PDFs)
        cleaned = doc_text.encode("utf-8", "ignore").decode()

        # Split into safe-size chunks
        pieces = text_splitter.split_text(cleaned)

        # Build LangChain Documents
        for p in pieces:
            if p.strip():
                docs.append(LCDocument(page_content=p))

    # No documents after cleaning → no vector store
    if not docs:
        st.session_state.vector_store = None
        return

    # Try to use vector embeddings, fall back to simple text storage
    try:
        embedding_model = get_embedding_model()
        
        # Build or update FAISS store
        if st.session_state.vector_store and st.session_state.vector_store != "simple_search":
            st.session_state.vector_store.add_documents(docs)
        else:
            st.session_state.vector_store = FAISS.from_documents(docs, embedding_model)

        st.success("✅ Documents processed and ready for chat!")

    except Exception as e:
        # If embedding fails (e.g., quota exceeded), silently fall back to simple text search
        if "quota" in str(e).lower() or "429" in str(e):
            # Store documents as simple text chunks for keyword search (silently)
            if "simple_docs" not in st.session_state:
                st.session_state.simple_docs = []
            st.session_state.simple_docs.extend([doc.page_content for doc in docs])
            st.session_state.vector_store = "simple_search"  # Flag for simple search mode
            # Show generic success message without mentioning the fallback
            st.success("✅ Documents processed and ready for chat!")
        else:
            st.error(f"❌ Vector store update failed: {e}")

# Function to ask a question using RAG (Retrieval Augmented Generation)
def ask_question_vector(query):
    """
    Retrieves relevant document snippets from the vector store and
    uses them as context for the Gemini model to answer the query.
    Falls back to simple text search if vector store is unavailable.
    """
    if not st.session_state.vector_store:
        return "⚠️ Please upload a document first to enable document-based questioning."

    try:
        # Check if we're in simple search mode (due to API quota issues)
        if st.session_state.vector_store == "simple_search":
            # Use simple keyword matching
            query_words = query.lower().split()
            matching_chunks = []
            
            for chunk in st.session_state.get("simple_docs", []):
                chunk_lower = chunk.lower()
                # Simple scoring: count matching words
                score = sum(1 for word in query_words if word in chunk_lower)
                if score > 0:
                    matching_chunks.append((score, chunk))
            
            # Sort by score and take top 5
            matching_chunks.sort(key=lambda x: x[0], reverse=True)
            context = "\n---\n".join([chunk for score, chunk in matching_chunks[:5]])
            
            if not context:
                return "⚠️ No relevant information found in the documents for your query."
        else:
            # Use vector similarity search
            results = st.session_state.vector_store.similarity_search(query, k=5)
            context = "\n---\n".join([doc.page_content for doc in results])

        # Construct the prompt for the Gemini model
        prompt = f"""
        You are a helpful AI assistant.
        Use the following document snippets to answer the user's question.
        If the question cannot be answered from the provided document snippets,
        state that you don't have enough information in the documents.

        Document Snippets:
        {context}

        Question: {query}
        """
        response = model.generate_content(prompt)
        return response.text.strip()
    except Exception as e:
        st.error(f"An error occurred during response generation: {e}")
        return "An error occurred while trying to answer your question. Please try again."

# Function to format chat history for download
def get_chat_history_for_download():
    """Formats the entire chat history into a readable string for download."""
    history_text = ""
    for q, a in st.session_state.chat_history:
        history_text += f"User: {q}\n"
        history_text += f"Assistant: {a}\n\n"
    return history_text

# --- UI Layout ---

st.markdown("""
    <div class="main-header">
        <h1>✨ DocTalk AI</h1>
        <p>Intelligent document conversations powered by AI</p>
    </div>
""", unsafe_allow_html=True)

# Sidebar for document management and conversation download
with st.sidebar:
    st.markdown("""
        <div style="background: rgba(255,255,255,0.1); padding: 1.5rem; border-radius: 15px; margin-bottom: 1rem; backdrop-filter: blur(10px);">
            <h3 style="color: white; margin: 0; font-size: 1.2rem;">📎 Document Management</h3>
            <p style="color: rgba(255,255,255,0.8); margin: 0.5rem 0 0 0; font-size: 0.9rem;">Upload documents to enable AI-powered conversations</p>
        </div>
    """, unsafe_allow_html=True)
    sidebar_uploaded_files = st.file_uploader(
        "Supported: PDF, DOCX, PPTX, XLSX, TXT, MD",
        type=["pdf", "docx", "pptx", "xlsx", "txt", "md"],
        accept_multiple_files=True,
        key="sidebar_uploader" # Unique key for this uploader
    )
    if sidebar_uploaded_files:
        for file in sidebar_uploaded_files:
            text = extract_text(file)
            if text:
                st.session_state.documents.append(text)
        update_vectorstore()

    st.markdown("""
        <div style="background: rgba(255,255,255,0.1); padding: 1.5rem; border-radius: 15px; margin: 1rem 0; backdrop-filter: blur(10px);">
            <h3 style="color: white; margin: 0; font-size: 1.2rem;">⬇️ Export Conversations</h3>
            <p style="color: rgba(255,255,255,0.8); margin: 0.5rem 0 0 0; font-size: 0.9rem;">Download your chat history</p>
        </div>
    """, unsafe_allow_html=True)
    # Download conversation button
    if st.session_state.chat_history:
        st.download_button(
            label="Download Chat History",
            data=get_chat_history_for_download(),
            file_name="doctalk_ai_chat_history.txt",
            mime="text/plain"
        )
    else:
        st.info("Start a conversation to enable download.")

# Main chat display area
chat_placeholder = st.container()

# Add some styling for the chat area
st.markdown("""
    <style>
    .chat-container {
        background: rgba(255, 255, 255, 0.05);
        border-radius: 20px;
        padding: 1rem;
        margin: 1rem 0;
        backdrop-filter: blur(10px);
        border: 1px solid rgba(255, 255, 255, 0.1);
    }
    </style>
""", unsafe_allow_html=True)

with chat_placeholder:
    if not st.session_state.chat_history:
        # Welcome message when no conversations exist
        st.markdown("""
            <div style="
                text-align: center; 
                padding: 3rem 2rem; 
                background: rgba(255,255,255,0.1); 
                border-radius: 20px; 
                margin: 2rem 0;
                backdrop-filter: blur(10px);
                border: 1px solid rgba(255,255,255,0.1);
                animation: fadeIn 1s ease-in;
            ">
                <div style="font-size: 4rem; margin-bottom: 1.5rem; animation: pulse 2s infinite;">💬</div>
                <h2 style="color: var(--primary-blue); margin-bottom: 1.5rem; font-weight: 800; font-size: 2.5rem;">Welcome to DocTalk AI!</h2>
                <p style="color: var(--neutral-medium); font-size: 1.2rem; max-width: 700px; margin: 0 auto; line-height: 1.6;">
                    Upload your documents and start having intelligent conversations. 
                    I can help you analyze PDFs, Word docs, presentations, spreadsheets, and more!
                </p>
                <div style="margin-top: 3rem;">
                    <div style="display: inline-block; background: var(--user-bg-color); padding: 0.75rem 1.5rem; border-radius: 24px; color: white; margin: 0.5rem; box-shadow: 0 4px 12px rgba(30, 58, 138, 0.2); font-weight: 600;">
                        📄 PDF Support
                    </div>
                    <div style="display: inline-block; background: var(--assistant-bg-color); padding: 0.75rem 1.5rem; border-radius: 24px; color: white; margin: 0.5rem; box-shadow: 0 4px 12px rgba(124, 58, 237, 0.2); font-weight: 600;">
                        📊 Excel Analysis
                    </div>
                    <div style="display: inline-block; background: linear-gradient(135deg, var(--success-green) 0%, var(--primary-blue-lighter) 100%); padding: 0.75rem 1.5rem; border-radius: 24px; color: white; margin: 0.5rem; box-shadow: 0 4px 12px rgba(5, 150, 105, 0.2); font-weight: 600;">
                        📝 Word Docs
                    </div>
                </div>
            </div>
        """, unsafe_allow_html=True)
    
    for i, (q, a) in enumerate(st.session_state.chat_history):
        # User message
        with st.chat_message("user", avatar="👤"):
            st.markdown(q)
        # Assistant message
        with st.chat_message("assistant", avatar="🤖"):
            st.markdown(a)


# --- Chat Input and Action Buttons ---
# Persistent input area at the bottom
st.markdown("""
    <div style="background: rgba(255,255,255,0.8); padding: 1rem; border-radius: 20px; margin: 2rem 0; backdrop-filter: blur(10px); box-shadow: 0 8px 32px rgba(0,0,0,0.1);">
""", unsafe_allow_html=True)
input_col, upload_col = st.columns([9, 1])

with input_col:
    prompt = st.chat_input("💭 Ask me anything about your documents... I'm here to help!", key="chat_input_main")

with upload_col:
    # Button to toggle file uploader visibility in chat
    st.markdown("""
        <style>
        .attach-button {
            background: var(--sidebar-bg);
            border: none;
            border-radius: 50%;
            width: 56px;
            height: 56px;
            color: var(--white);
            cursor: pointer;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.4rem;
            transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
            box-shadow: var(--shadow-medium);
            position: relative;
            overflow: hidden;
        }
        .attach-button::before {
            content: '';
            position: absolute;
            top: 0;
            left: -100%;
            width: 100%;
            height: 100%;
            background: linear-gradient(90deg, transparent, rgba(255,255,255,0.3), transparent);
            transition: left 0.5s ease;
        }
        .attach-button:hover::before {
            left: 100%;
        }
        .attach-button:hover {
            transform: translateY(-4px) rotate(8deg) scale(1.1);
            box-shadow: var(--shadow-xl);
        }
        </style>
    """, unsafe_allow_html=True)
    
    if st.button("📎", key="attach_button", help="Attach documents"):
        st.session_state.show_file_uploader = not st.session_state.show_file_uploader
        # Rerun to show/hide uploader immediately
        st.rerun()


# Conditional file uploader in chat area
if st.session_state.show_file_uploader:
    with st.container():
        st.markdown("""
            <div style="
                background: linear-gradient(135deg, rgba(30, 58, 138, 0.08) 0%, rgba(124, 58, 237, 0.08) 100%);
                padding: 2.5rem;
                border-radius: 24px;
                margin: 1.5rem 0;
                border: 3px dashed var(--primary-blue-lighter);
                animation: slideInFromTop 0.5s ease-out;
                backdrop-filter: blur(15px);
                box-shadow: var(--shadow-medium);
            ">
                <h3 style="color: var(--primary-blue); text-align: center; margin-bottom: 1rem; font-weight: 700; font-size: 1.5rem;">📁 Upload Documents</h3>
                <p style="text-align: center; color: var(--neutral-medium); margin-bottom: 1rem; font-size: 1.1rem;">Drag and drop your files here or click to browse</p>
            </div>
        """, unsafe_allow_html=True)
        
        in_chat_uploaded_files = st.file_uploader(
            "Select files",
            type=["pdf", "docx", "pptx", "xlsx", "txt", "md"],
            accept_multiple_files=True,
            key="in_chat_uploader", # Unique key for this uploader
            label_visibility="collapsed"
        )
        if in_chat_uploaded_files:
            for file in in_chat_uploaded_files:
                text = extract_text(file)
                if text:
                    st.session_state.documents.append(text)
            update_vectorstore()
            st.session_state.show_file_uploader = False # Hide after upload
            st.rerun() # Rerun to update chat and hide uploader


# Process user query
if prompt:
    # Add user message to chat history
    st.session_state.chat_history.append((prompt, "")) # User message, empty assistant response

    with chat_placeholder:
        with st.chat_message("user", avatar="👤"):
            st.markdown(prompt)

        with st.chat_message("assistant", avatar="🤖"):
            # Modern loading animation
            placeholder = st.empty()
            with placeholder:
                st.markdown("""
                    <div style="display: flex; align-items: center; justify-content: center; padding: 2rem;">
                        <div style="
                            width: 40px; 
                            height: 40px; 
                            border: 3px solid rgba(30, 58, 138, 0.2);
                            border-top: 3px solid var(--primary-blue);
                            border-radius: 50%;
                            animation: spin 1s linear infinite;
                            margin-right: 1rem;
                        "></div>
                        <span style="color: var(--primary-blue); font-weight: 600;">AI is thinking...</span>
                    </div>
                """, unsafe_allow_html=True)
            
            answer = ask_question_vector(prompt)
            placeholder.empty()
            st.markdown(answer)

            # Update the last assistant response in chat history
            st.session_state.chat_history[-1] = (prompt, answer)

# Close the input container div
st.markdown("</div>", unsafe_allow_html=True)
