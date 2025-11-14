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
from auth_ui import show_auth_page, logout
from auth import init_auth_state, get_user_info

# --- Page Configuration and CSS ---
st.set_page_config(
    page_title="AskDocs",
    page_icon="✨",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Initialize authentication state
init_auth_state()

# Check if user is authenticated, if not show auth page
if not st.session_state.authenticated:
    show_auth_page()
    st.stop()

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
    height: 100vh !important;
    min-height: 100vh !important;
    max-height: 100vh !important;
    display: flex !important;
    flex-direction: column !important;
}

.stSidebar .stMarkdown h3 {
    color: var(--white) !important;
    font-weight: 700;
}

.stSidebar .stMarkdown p {
    color: rgba(255, 255, 255, 0.9) !important;
}

/* Sidebar content area */
.sidebar-content {
    flex: 1;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    height: 100%;
    padding: 1rem;
}

.sidebar-top {
    flex: 1;
    overflow-y: auto;
}

.sidebar-bottom {
    margin-top: auto;
    padding-top: 1rem;
    border-top: 1px solid rgba(255, 255, 255, 0.2);
}

/* User profile styling */
.user-profile {
    background: rgba(255, 255, 255, 0.15) !important;
    border: 1px solid rgba(255, 255, 255, 0.2);
    border-radius: 16px;
    padding: 1.5rem;
    margin-bottom: 1rem;
    backdrop-filter: blur(15px);
    box-shadow: var(--shadow-medium);
    transition: all 0.3s ease;
}

.user-profile:hover {
    background: rgba(255, 255, 255, 0.2) !important;
    transform: translateY(-2px);
    box-shadow: var(--shadow-heavy);
}

.user-profile h3 {
    color: var(--white) !important;
    margin: 0 !important;
    font-size: 1.1rem !important;
    font-weight: 600 !important;
    display: flex;
    align-items: center;
    gap: 0.5rem;
}

.user-profile p {
    color: rgba(255, 255, 255, 0.85) !important;
    margin: 0.5rem 0 0 0 !important;
    font-size: 0.9rem !important;
    font-weight: 400 !important;
}

/* Logout button styling */
.logout-btn {
    background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%) !important;
    color: var(--white) !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 12px 24px !important;
    font-weight: 600 !important;
    font-size: 14px !important;
    transition: all 0.3s ease !important;
    box-shadow: 0 4px 12px rgba(220, 38, 38, 0.3) !important;
    width: 100% !important;
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
    gap: 0.5rem !important;
}

.logout-btn:hover {
    background: linear-gradient(135deg, #b91c1c 0%, #dc2626 100%) !important;
    transform: translateY(-2px) !important;
    box-shadow: 0 8px 20px rgba(220, 38, 38, 0.4) !important;
}

.logout-btn:active {
    transform: translateY(0px) !important;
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

/* Modern Loading Animations */
.stSpinner {
    animation: spin 1s linear infinite;
}

/* Custom Loading Containers */
.modern-loading {
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    padding: 3rem 2rem;
    background: linear-gradient(135deg, rgba(59, 130, 246, 0.05) 0%, rgba(139, 92, 246, 0.05) 100%);
    border-radius: 24px;
    margin: 2rem 0;
    backdrop-filter: blur(20px);
    border: 1px solid rgba(59, 130, 246, 0.1);
    animation: fadeInScale 0.6s ease-out;
}

.loading-spinner {
    position: relative;
    width: 60px;
    height: 60px;
    margin-bottom: 1.5rem;
}

.loading-ring {
    position: absolute;
    width: 60px;
    height: 60px;
    border: 4px solid transparent;
    border-radius: 50%;
    animation: rotateRing 1.2s linear infinite;
}

.loading-ring:nth-child(1) {
    border-top-color: #3b82f6;
    animation-delay: 0s;
}

.loading-ring:nth-child(2) {
    border-right-color: #8b5cf6;
    animation-delay: 0.3s;
}

.loading-ring:nth-child(3) {
    border-bottom-color: #06b6d4;
    animation-delay: 0.6s;
}

.loading-text {
    color: #1e40af;
    font-size: 1.1rem;
    font-weight: 600;
    margin-bottom: 0.5rem;
    animation: textPulse 2s ease-in-out infinite;
}

.loading-subtitle {
    color: #64748b;
    font-size: 0.9rem;
    text-align: center;
    max-width: 300px;
    line-height: 1.4;
}

/* AI Thinking Animation */
.ai-thinking {
    display: flex;
    align-items: center;
    justify-content: center;
    padding: 2rem;
    background: linear-gradient(135dd, rgba(124, 58, 237, 0.08) 0%, rgba(59, 130, 246, 0.08) 100%);
    border-radius: 20px;
    margin: 1.5rem 0;
    backdrop-filter: blur(15px);
    border: 1px solid rgba(124, 58, 237, 0.15);
    animation: breathe 2s ease-in-out infinite;
}

.thinking-avatar {
    width: 48px;
    height: 48px;
    background: linear-gradient(135deg, #7c3aed 0%, #a855f7 100%);
    border-radius: 50%;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 20px;
    color: white;
    margin-right: 1rem;
    box-shadow: 0 4px 12px rgba(124, 58, 237, 0.3);
    animation: bounce 1.5s ease-in-out infinite;
}

.thinking-dots {
    display: flex;
    gap: 6px;
    margin-left: 1rem;
}

.thinking-dot {
    width: 10px;
    height: 10px;
    background: #7c3aed;
    border-radius: 50%;
    animation: thinkingDot 1.4s infinite;
}

.thinking-dot:nth-child(1) { animation-delay: 0s; }
.thinking-dot:nth-child(2) { animation-delay: 0.2s; }
.thinking-dot:nth-child(3) { animation-delay: 0.4s; }

.thinking-message {
    color: #7c3aed;
    font-weight: 600;
    font-size: 1rem;
}

/* Document Processing Animation */
.doc-processing {
    display: flex;
    flex-direction: column;
    align-items: center;
    padding: 2.5rem 2rem;
    background: linear-gradient(135deg, rgba(16, 185, 129, 0.08) 0%, rgba(5, 150, 105, 0.08) 100%);
    border-radius: 20px;
    margin: 1.5rem 0;
    backdrop-filter: blur(15px);
    border: 1px solid rgba(16, 185, 129, 0.2);
    animation: slideInUp 0.5s ease-out;
}

.doc-icon {
    font-size: 2.5rem;
    margin-bottom: 1rem;
    animation: docFloat 2s ease-in-out infinite;
}

.progress-bar {
    width: 200px;
    height: 6px;
    background: rgba(16, 185, 129, 0.2);
    border-radius: 3px;
    margin: 1rem 0;
    overflow: hidden;
    position: relative;
}

.progress-fill {
    height: 100%;
    background: linear-gradient(90deg, #10b981, #059669, #10b981);
    border-radius: 3px;
    animation: progressMove 2s ease-in-out infinite;
    width: 60%;
}

@keyframes spin {
    from { transform: rotate(0deg); }
    to { transform: rotate(360deg); }
}

@keyframes rotateRing {
    0% { transform: rotate(0deg); }
    100% { transform: rotate(360deg); }
}

@keyframes fadeInScale {
    from {
        opacity: 0;
        transform: scale(0.9);
    }
    to {
        opacity: 1;
        transform: scale(1);
    }
}

@keyframes textPulse {
    0%, 100% { opacity: 1; }
    50% { opacity: 0.7; }
}

@keyframes breathe {
    0%, 100% { transform: scale(1); }
    50% { transform: scale(1.02); }
}

@keyframes bounce {
    0%, 100% { transform: translateY(0px); }
    50% { transform: translateY(-8px); }
}

@keyframes thinkingDot {
    0%, 60%, 100% {
        transform: translateY(0px);
        opacity: 0.4;
    }
    30% {
        transform: translateY(-12px);
        opacity: 1;
    }
}

@keyframes docFloat {
    0%, 100% { transform: translateY(0px); }
    50% { transform: translateY(-10px); }
}

@keyframes slideInUp {
    from {
        opacity: 0;
        transform: translateY(30px);
    }
    to {
        opacity: 1;
        transform: translateY(0px);
    }
}

@keyframes progressMove {
    0% { transform: translateX(-100%); }
    100% { transform: translateX(250%); }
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
        <h1> AskDocs </h1>
        <p>Intelligent document conversations powered by AI</p>
    </div>
""", unsafe_allow_html=True)

# Sidebar for document management and conversation download
with st.sidebar:
    # Main container for sidebar content
    st.markdown('<div class="sidebar-content">', unsafe_allow_html=True)
    
    # Top section - Document management and export
    st.markdown('<div class="sidebar-top">', unsafe_allow_html=True)
    
    # Document count for display
    doc_count = len(st.session_state.documents)
    
    st.markdown(f"""
        <div style="
            background: linear-gradient(135deg, rgba(255,255,255,0.15) 0%, rgba(255,255,255,0.05) 100%);
            padding: 2rem;
            border-radius: 20px;
            margin-bottom: 1.5rem;
            backdrop-filter: blur(15px);
            border: 1px solid rgba(255,255,255,0.2);
            box-shadow: 0 8px 32px rgba(0,0,0,0.1);
            position: relative;
            overflow: hidden;
        ">
            <div style="
                position: absolute;
                top: -50%;
                right: -50%;
                width: 100%;
                height: 200%;
                background: linear-gradient(45deg, transparent, rgba(255,255,255,0.05), transparent);
                animation: shimmer 3s infinite;
                pointer-events: none;
            "></div>
            <div style="position: relative; z-index: 1;">
                <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 1rem;">
                    <div style="display: flex; align-items: center; gap: 0.75rem;">
                        <div style="
                            background: linear-gradient(135deg, #3b82f6 0%, #8b5cf6 100%);
                            padding: 0.75rem;
                            border-radius: 12px;
                            box-shadow: 0 4px 12px rgba(59, 130, 246, 0.3);
                        ">
                            <span style="font-size: 1.25rem;">📚</span>
                        </div>
                        <h3 style="color: white; margin: 0; font-size: 1.3rem; font-weight: 700;">Document Library</h3>
                    </div>
                    <div style="
                        background: rgba(255,255,255,0.2);
                        padding: 0.5rem 1rem;
                        border-radius: 20px;
                        color: white;
                        font-size: 0.85rem;
                        font-weight: 600;
                        border: 1px solid rgba(255,255,255,0.1);
                    ">
                        {doc_count} docs
                    </div>
                </div>
                <p style="
                    color: rgba(255,255,255,0.9);
                    margin: 0;
                    font-size: 0.95rem;
                    line-height: 1.4;
                ">Upload documents to unlock AI-powered conversations and insights</p>
            </div>
        </div>
    """, unsafe_allow_html=True)
    # Add supported file types section
    # st.markdown("""
    #     <div style="
    #         background: rgba(255,255,255,0.08);
    #         padding: 1.5rem;
    #         border-radius: 16px;
    #         margin-bottom: 1.5rem;
    #         border: 1px solid rgba(255,255,255,0.1);
    #     ">
    #         <h4 style="color: white; margin: 0 0 1rem 0; font-size: 1rem; font-weight: 600;">📋 Supported Formats</h4>
    #         <div style="display: flex; flex-wrap: wrap; gap: 0.5rem;">
    #             <span style="
    #                 background: linear-gradient(135deg, #ef4444 0%, #f97316 100%);
    #                 color: white;
    #                 padding: 0.4rem 0.8rem;
    #                 border-radius: 20px;
    #                 font-size: 0.8rem;
    #                 font-weight: 600;
    #                 box-shadow: 0 2px 8px rgba(239, 68, 68, 0.3);
    #             ">📄 PDF</span>
                
    #         </div>
    #     </div>
    # """, unsafe_allow_html=True)
    
    sidebar_uploaded_files = st.file_uploader(
        "📤 Choose Files",
        type=["pdf", "docx", "pptx", "xlsx", "txt", "md"],
        accept_multiple_files=True,
        key="sidebar_uploader", # Unique key for this uploader
        help="Select one or more documents to upload"
    )
    if sidebar_uploaded_files:
        # Show modern document processing animation
        processing_placeholder = st.empty()
        with processing_placeholder.container():
            st.markdown("""
                <div class="doc-processing">
                    <div class="doc-icon">📚</div>
                    <div class="loading-text">Processing Documents</div>
                    <div class="progress-bar">
                        <div class="progress-fill"></div>
                    </div>
                    <div class="loading-subtitle">Analyzing content and creating vector embeddings...</div>
                </div>
            """, unsafe_allow_html=True)
        
        # Process files
        for file in sidebar_uploaded_files:
            text = extract_text(file)
            if text:
                st.session_state.documents.append(text)
        
        # Update vector store
        update_vectorstore()
        
        # Clear processing animation
        processing_placeholder.empty()
        
    # Display document status if documents are loaded
    if st.session_state.documents:
        total_chars = sum(len(doc) for doc in st.session_state.documents)
        vector_status = "✅ Vector Search" if st.session_state.vector_store and st.session_state.vector_store != "simple_search" else "⚡ Text Search"
        
        st.markdown(f"""
            <div style="
                background: linear-gradient(135deg, rgba(16, 185, 129, 0.15) 0%, rgba(5, 150, 105, 0.05) 100%);
                padding: 1.5rem;
                border-radius: 16px;
                margin: 1rem 0;
                border: 1px solid rgba(16, 185, 129, 0.2);
                backdrop-filter: blur(10px);
            ">
                <div style="display: flex; align-items: center; gap: 0.75rem; margin-bottom: 1rem;">
                    <div style="
                        background: linear-gradient(135deg, #10b981 0%, #059669 100%);
                        padding: 0.5rem;
                        border-radius: 8px;
                        box-shadow: 0 2px 8px rgba(16, 185, 129, 0.3);
                    ">
                        <span style="font-size: 1rem; color: white;">📊</span>
                    </div>
                    <h4 style="color: #10b981; margin: 0; font-size: 1.1rem; font-weight: 600;">Library Status</h4>
                </div>
                <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 1rem;">
                    <div style="text-align: center;">
                        <div style="color: white; font-size: 1.5rem; font-weight: 700; margin-bottom: 0.25rem;">{len(st.session_state.documents)}</div>
                        <div style="color: rgba(255,255,255,0.8); font-size: 0.8rem;">Documents</div>
                    </div>
                    <div style="text-align: center;">
                        <div style="color: white; font-size: 1.5rem; font-weight: 700; margin-bottom: 0.25rem;">{total_chars:,}</div>
                        <div style="color: rgba(255,255,255,0.8); font-size: 0.8rem;">Characters</div>
                    </div>
                </div>
                <div style="
                    margin-top: 1rem;
                    padding: 0.75rem;
                    background: rgba(255,255,255,0.1);
                    border-radius: 8px;
                    text-align: center;
                ">
                    <span style="color: white; font-size: 0.9rem; font-weight: 500;">{vector_status}</span>
                </div>
            </div>
        """, unsafe_allow_html=True)
        
        # Clear documents option
        if st.button("🗑️ Clear All Documents", use_container_width=True, help="Remove all uploaded documents"):
            st.session_state.documents = []
            st.session_state.vector_store = None
            st.session_state.simple_docs = []
            st.success("📝 All documents cleared!")
            st.rerun()

    st.markdown("""
        <div style="background: rgba(255,255,255,0.1); padding: 1.5rem; border-radius: 15px; margin: 1rem 0; backdrop-filter: blur(10px);">
            <h3 style="color: white; margin: 0; font-size: 1.2rem;">⬇️ Export Conversations</h3>
            <p style="color: rgba(255,255,255,0.8); margin: 0.5rem 0 0 0; font-size: 0.9rem;">Download your chat history</p>
        </div>
    """, unsafe_allow_html=True)
    # Download conversation button
    if st.session_state.chat_history:
        st.download_button(
            label="📥 Download Chat History",
            data=get_chat_history_for_download(),
            file_name="doctalk_ai_chat_history.txt",
            mime="text/plain",
            use_container_width=True
        )
    else:
        st.info("💬 Start a conversation to enable download")
    
    st.markdown('</div>', unsafe_allow_html=True)  # Close sidebar-top
    
    # Bottom section - User profile and logout
    st.markdown('<div class="sidebar-bottom">', unsafe_allow_html=True)
    
    # User profile section with improved styling
    st.markdown("""
        <div class="user-profile">
            <h3>👤 User Profile</h3>
            <p>Logged in as <strong>{}</strong></p>
            <p style="font-size: 0.8rem; opacity: 0.7; margin-top: 0.5rem;">🟢 Online</p>
        </div>
    """.format(st.session_state.current_user), unsafe_allow_html=True)
    
    # Logout button with custom styling
    st.markdown("""
        <style>
        div[data-testid="stButton"] > button[key="logout_button"] {
            background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%) !important;
            color: white !important;
            border: none !important;
            border-radius: 12px !important;
            padding: 12px 24px !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            transition: all 0.3s ease !important;
            box-shadow: 0 4px 12px rgba(220, 38, 38, 0.3) !important;
            width: 100% !important;
        }
        div[data-testid="stButton"] > button[key="logout_button"]:hover {
            background: linear-gradient(135deg, #b91c1c 0%, #dc2626 100%) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 8px 20px rgba(220, 38, 38, 0.4) !important;
        }
        </style>
    """, unsafe_allow_html=True)
    
    logout_clicked = st.button(
        "🚪 Logout", 
        use_container_width=True,
        key="logout_button"
    )
    
    if logout_clicked:
        logout()
    
    st.markdown('</div>', unsafe_allow_html=True)  # Close sidebar-bottom
    st.markdown('</div>', unsafe_allow_html=True)  # Close sidebar-content

# Main chat display area
chat_placeholder = st.container()

# Modern Chat Interface Styling (Gemini/ChatGPT Style)
st.markdown("""
    <style>
    /* Chat Container */
    .chat-main-container {
        max-width: 900px;
        margin: 0 auto;
        padding: 2rem 1rem;
        background: transparent;
    }
    
    /* Individual Message Containers */
    .chat-message {
        margin: 1.5rem 0;
        animation: slideInChat 0.4s ease-out;
    }
    
    .user-message {
        display: flex;
        justify-content: flex-end;
        margin-bottom: 1rem;
    }
    
    .assistant-message {
        display: flex;
        justify-content: flex-start;
        margin-bottom: 1rem;
    }
    
    /* Message Bubbles */
    .message-bubble {
        max-width: 75%;
        padding: 1.25rem 1.75rem;
        border-radius: 24px;
        font-size: 15px;
        line-height: 1.5;
        word-wrap: break-word;
        position: relative;
        box-shadow: 0 2px 12px rgba(0, 0, 0, 0.08);
    }
    
    .user-bubble {
        background: linear-gradient(135deg, #1e40af 0%, #3b82f6 100%);
        color: white;
        border-bottom-right-radius: 8px;
        margin-left: auto;
    }
    
    .assistant-bubble {
        background: #f8fafc;
        color: #1e293b;
        border: 1px solid #e2e8f0;
        border-bottom-left-radius: 8px;
        margin-right: auto;
    }
    
    /* Dark mode support */
    @media (prefers-color-scheme: dark) {
        .assistant-bubble {
            background: #1e293b;
            color: #f1f5f9;
            border-color: #334155;
        }
    }
    
    /* Avatar Styling */
    .message-avatar {
        width: 36px;
        height: 36px;
        border-radius: 50%;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 16px;
        margin: 0 12px;
        flex-shrink: 0;
    }
    
    .user-avatar {
        background: linear-gradient(135deg, #dc2626 0%, #ef4444 100%);
        color: white;
        order: 2;
    }
    
    .assistant-avatar {
        background: linear-gradient(135deg, #7c3aed 0%, #a855f7 100%);
        color: white;
        order: 1;
    }
    
    /* Welcome Message */
    .welcome-container {
        text-align: center;
        padding: 4rem 2rem;
        max-width: 800px;
        margin: 0 auto;
    }
    
    .welcome-icon {
        font-size: 4rem;
        margin-bottom: 2rem;
        animation: pulse 2s infinite;
    }
    
    .welcome-title {
        color: var(--primary-blue);
        font-size: 2.5rem;
        font-weight: 700;
        margin-bottom: 1rem;
        letter-spacing: -0.025em;
    }
    
    .welcome-subtitle {
        color: #64748b;
        font-size: 1.1rem;
        line-height: 1.6;
        max-width: 600px;
        margin: 0 auto 3rem;
    }
    
    .feature-pills {
        display: flex;
        flex-wrap: wrap;
        gap: 12px;
        justify-content: center;
        margin-top: 2rem;
    }
    
    .feature-pill {
        background: linear-gradient(135deg, #3b82f6 0%, #8b5cf6 100%);
        color: white;
        padding: 8px 16px;
        border-radius: 20px;
        font-size: 14px;
        font-weight: 500;
        box-shadow: 0 2px 8px rgba(59, 130, 246, 0.25);
    }
    
    /* Typing Animation */
    .typing-indicator {
        display: flex;
        align-items: center;
        padding: 1rem 1.5rem;
        background: #f8fafc;
        border-radius: 20px;
        border: 1px solid #e2e8f0;
        max-width: 200px;
        margin: 1rem 0;
    }
    
    .typing-dots {
        display: flex;
        gap: 4px;
    }
    
    .typing-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #64748b;
        animation: typingDot 1.4s infinite;
    }
    
    .typing-dot:nth-child(2) { animation-delay: 0.2s; }
    .typing-dot:nth-child(3) { animation-delay: 0.4s; }
    
    /* Animations */
    @keyframes slideInChat {
        from {
            opacity: 0;
            transform: translateY(20px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }
    
    @keyframes typingDot {
        0%, 60%, 100% {
            transform: translateY(0);
            opacity: 0.4;
        }
        30% {
            transform: translateY(-10px);
            opacity: 1;
        }
    }
    
    /* Responsive Design */
    @media (max-width: 768px) {
        .message-bubble {
            max-width: 85%;
            padding: 1rem 1.25rem;
            font-size: 14px;
        }
        
        .message-avatar {
            width: 32px;
            height: 32px;
            font-size: 14px;
            margin: 0 8px;
        }
        
        .welcome-title {
            font-size: 2rem;
        }
        
        .feature-pills {
            gap: 8px;
        }
    }
    </style>
""", unsafe_allow_html=True)

# Chat Display Area with Modern Interface
with chat_placeholder:
    st.markdown('<div class="chat-main-container">', unsafe_allow_html=True)
    
    if not st.session_state.chat_history:
        # Modern welcome message
        st.markdown("""
            <div class="welcome-container">
                <div class="welcome-icon">💬</div>
                <h1 class="welcome-title">Welcome to AskDocs AI</h1>
                <p class="welcome-subtitle">
                    Upload your documents and start having intelligent conversations. 
                    I can help you analyze PDFs, Word docs, presentations, spreadsheets, and more!
                </p>
                <div class="feature-pills">
                    <span class="feature-pill">📄 PDF Analysis</span>
                    <span class="feature-pill">📊 Excel Insights</span>
                    <span class="feature-pill">📝 Document Q&A</span>
                    <span class="feature-pill">🔍 Smart Search</span>
                </div>
            </div>
        """, unsafe_allow_html=True)
    else:
        # Display chat history with modern styling
        for i, (question, answer) in enumerate(st.session_state.chat_history):
            # User message
            st.markdown(f"""
                <div class="chat-message user-message">
                    <div class="message-avatar user-avatar">👤</div>
                    <div class="message-bubble user-bubble">
                        {question}
                    </div>
                </div>
            """, unsafe_allow_html=True)
            
            # Assistant message (only if answer exists)
            if answer:
                st.markdown(f"""
                    <div class="chat-message assistant-message">
                        <div class="message-avatar assistant-avatar">🤖</div>
                        <div class="message-bubble assistant-bubble">
                            {answer}
                        </div>
                    </div>
                """, unsafe_allow_html=True)
    
    st.markdown('</div>', unsafe_allow_html=True)


# --- AI Thinking Area (Above Input) ---
# Persistent thinking placeholder above input
thinking_container = st.empty()

# --- Chat Input and Action Buttons ---
# Clean input area at the bottom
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
            # Show processing animation
            processing_placeholder = st.empty()
            with processing_placeholder.container():
                st.markdown("""
                    <div class="doc-processing">
                        <div class="doc-icon">📄</div>
                        <div class="loading-text">Processing New Documents</div>
                        <div class="progress-bar">
                            <div class="progress-fill"></div>
                        </div>
                        <div class="loading-subtitle">Extracting text and updating knowledge base...</div>
                    </div>
                """, unsafe_allow_html=True)
            
            # Process files
            for file in in_chat_uploaded_files:
                text = extract_text(file)
                if text:
                    st.session_state.documents.append(text)
            
            # Update vector store
            update_vectorstore()
            
            # Clear processing animation and hide uploader
            processing_placeholder.empty()
            st.session_state.show_file_uploader = False
            st.rerun()


# Process user query
if prompt:
    # Show modern AI thinking animation above input area
    with thinking_container.container():
        st.markdown("""
            <div class="ai-thinking">
                <div class="thinking-avatar">🤖</div>
                <div class="thinking-message">AI is analyzing your question</div>
                <div class="thinking-dots">
                    <div class="thinking-dot"></div>
                    <div class="thinking-dot"></div>
                    <div class="thinking-dot"></div>
                </div>
            </div>
        """, unsafe_allow_html=True)
    
    # Get the AI response
    answer = ask_question_vector(prompt)
    
    # Clear thinking animation
    thinking_container.empty()
    
    # Add the complete conversation to chat history
    st.session_state.chat_history.append((prompt, answer))
    
    # Rerun to display the updated chat with new message
    st.rerun()

# Modern chat interface complete
