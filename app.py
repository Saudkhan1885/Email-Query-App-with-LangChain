import streamlit as st
from datetime import datetime, timedelta
import requests
import msal
import os
import json
from langchain.schema import Document
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain_community.embeddings import OpenAIEmbeddings
from langchain_community.vectorstores import Chroma
from langchain.chains import RetrievalQA
from langchain_community.llms import OpenAI

# Page/UI config and styling (UI-only changes)
st.set_page_config(page_title="Email Query App", page_icon="📧", layout="wide")
st.markdown(
    """
    <style>
      /* Hide default Streamlit header to use custom one */
      [data-testid="stHeader"] { display: none; }

      /* Fixed, elegant header */
      .app-fixed-header {
        position: sticky;
        top: 0;
        z-index: 1000;
        background: rgba(16, 18, 23, 0.75);
        backdrop-filter: blur(6px);
        -webkit-backdrop-filter: blur(6px);
        border-bottom: 1px solid rgba(250, 250, 250, 0.08);
        padding: 0.75rem 0;
      }
      .app-fixed-header h1 {
        margin: 0;
        font-size: 1.35rem;
        font-weight: 600;
      }

      /* Nicer main content spacing */
      .block-container {
        padding-top: 0.75rem;
      }

      /* Chat message styling */
      [data-testid="stChatMessage"] {
        border: 1px solid rgba(250, 250, 250, 0.08);
        border-radius: 12px;
        padding: 0.5rem 0.75rem;
        background: rgba(255, 255, 255, 0.02);
      }
      /* Subtle styling for sidebar sections */
      section[data-testid="stSidebar"] .stButton>button {
        border-radius: 8px;
      }
      section[data-testid="stSidebar"] .stHeading, section[data-testid="stSidebar"] .stTextInput, section[data-testid="stSidebar"] .stDateInput {
        margin-bottom: 0.25rem;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# Fixed header (stays on top; does not scroll with chat)
st.markdown(
    """
    <div class="app-fixed-header">
      <h1>📧 Email Query App with LangChain</h1>
    </div>
    """,
    unsafe_allow_html=True,
)

# Config
CLIENT_ID = st.secrets["CLIENT_ID"]
TENANT_ID = st.secrets["TENANT_ID"]  # Use "common" for personal Outlook
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["https://graph.microsoft.com/Mail.Read"]
CACHE_DIR = os.path.expanduser("~/.msal_cache")
os.makedirs(CACHE_DIR, exist_ok=True)
CACHE_FILE = os.path.join(CACHE_DIR, "msal_cache.json")

# Custom File-Based Token Cache (subclass SerializableTokenCache)
class FileTokenCache(msal.SerializableTokenCache):
    def __init__(self, file_path):
        super().__init__()
        self.file_path = file_path
        try:
            if os.path.exists(file_path):
                with open(file_path, 'r') as f:
                    self.deserialize(f.read())
        except Exception:
            pass  # Ignore errors on load (e.g., corrupt file)

    def save(self):
        # Always save after operations
        with open(self.file_path, 'w') as f:
            f.write(self.serialize())

# Initialize MSAL app with file cache
cache = FileTokenCache(CACHE_FILE)
app = msal.PublicClientApplication(
    CLIENT_ID, authority=AUTHORITY, token_cache=cache
)

# Initialize chat messages
if "messages" not in st.session_state:
    st.session_state.messages = []

# Sidebar: Date Selection and Raw Emails
st.sidebar.header("Select Date")
selected_date = st.sidebar.date_input("Pick a date", value=datetime.now().date())
date_str = selected_date.strftime('%Y-%m-%d')
vectorstore_key = f"vectorstore_{date_str}"

with st.sidebar.expander("View Raw Emails (after fetch)"):
    if "emails" in st.session_state:
        for i, email in enumerate(st.session_state.emails[:5]):  # Limit to 5 for brevity
            st.write(f"**Email {i+1}:**")
            st.json(email)

# Token Management
def get_or_refresh_token():
    """Get token from cache/session, refresh if needed."""
    if "token" in st.session_state:
        accounts = app.get_accounts()
        result = app.acquire_token_silent(SCOPES, account=accounts[0]) if accounts else None
        if result and "access_token" in result:
            st.session_state.token = result["access_token"]
            app.token_cache.save()  # Persist after refresh
            return st.session_state.token
    
    # Fall back to device flow
    return get_access_token()

def get_access_token():
    """Acquire new token interactively via device flow."""
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        st.error("Failed to initiate auth flow.")
        st.stop()
    st.info(f"Go to {flow['verification_uri']} and enter code: {flow['user_code']}")
    flow = app.acquire_token_by_device_flow(flow)
    if "access_token" in flow:
        st.session_state.token = flow["access_token"]
        app.token_cache.save()  # Persist after auth
        return flow["access_token"]
    else:
        st.error(f"Auth failed: {flow.get('error_description', 'Unknown error')}")
        st.stop()

def fetch_emails(token, date_str):
    """Fetch emails from the selected date using Graph API."""
    start_date = datetime.strptime(date_str, "%Y-%m-%d")
    end_date = start_date + timedelta(days=1)
    filter_query = f"receivedDateTime ge {start_date.isoformat()}Z and receivedDateTime lt {end_date.isoformat()}Z"
    
    headers = {"Authorization": f"Bearer {token}"}
    url = f"https://graph.microsoft.com/v1.0/me/messages?$filter={filter_query}&$select=subject,bodyPreview,from,receivedDateTime"
    
    response = requests.get(url, headers=headers)
    if response.status_code != 200:
        st.error(f"Failed to fetch emails: {response.text}")
        return []
    
    emails = response.json().get("value", [])
    return emails

def emails_to_documents(emails):
    """Convert emails to LangChain Documents."""
    docs = []
    for email in emails:
        content = f"Subject: {email.get('subject', 'No Subject')}\nFrom: {email['from']['emailAddress']['address']}\nDate: {email['receivedDateTime']}\nBody: {email.get('bodyPreview', 'No Body')}"
        doc = Document(page_content=content, metadata={"source": "email"})
        docs.append(doc)
    return docs

# Fetch Emails Button (with token reuse)
if st.sidebar.button("Fetch Emails for this Date"):
    with st.spinner("Fetching emails..."):
        token = get_or_refresh_token()
        emails = fetch_emails(token, date_str)
        st.session_state.emails = emails
        # Clear old vectorstore for new date (in-memory, no files)
        if vectorstore_key in st.session_state:
            del st.session_state[vectorstore_key]
        if "qa_chain" in st.session_state:
            del st.session_state.qa_chain
        st.sidebar.success(f"Fetched {len(emails)} emails!")

# Check if emails are loaded
if "emails" not in st.session_state or not st.session_state.emails:
    st.warning("Please select a date and fetch emails first.")
    st.stop()

# Process Emails into Vector Store (date-specific, in-memory)
if vectorstore_key not in st.session_state:
    with st.spinner("Processing emails with LangChain..."):
        docs = emails_to_documents(st.session_state.emails)
        
        # Split documents
        text_splitter = RecursiveCharacterTextSplitter(chunk_size=1000, chunk_overlap=200)
        splits = text_splitter.split_documents(docs)
        
        # Embed and store in Chroma (in-memory, no persist_dir)
        embeddings = OpenAIEmbeddings(openai_api_key=st.secrets["OPENAI_API_KEY"])
        vectorstore = Chroma.from_documents(
            documents=splits,
            embedding=embeddings
        )  # In-memory only
        
        # Setup QA Chain
        llm = OpenAI(temperature=0, openai_api_key=st.secrets["OPENAI_API_KEY"])
        qa_chain = RetrievalQA.from_chain_type(
            llm=llm,
            chain_type="stuff",
            retriever=vectorstore.as_retriever(search_kwargs={"k": 10})
        )
        
        st.session_state[vectorstore_key] = vectorstore
        st.session_state.qa_chain = qa_chain
    st.success("Emails processed! Ready for queries.")

# Chat Interface (Grok-like)
for message in st.session_state.messages:
    with st.chat_message(message["role"]):
        st.markdown(message["content"])

# Chat Input at Bottom
if prompt := st.chat_input("Ask a question about your emails..."):
    # Append user message
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)
    
    # Generate and append assistant response
    with st.chat_message("assistant"):
        with st.spinner("Answering..."):
            if len(st.session_state.emails) == 0:
                response = "No emails fetched for this date. Try another date!"
            else:
                answer = st.session_state.qa_chain.run(prompt)
                response = f"**Answer:** {answer}"
            st.markdown(response)
    st.session_state.messages.append({"role": "assistant", "content": response})
