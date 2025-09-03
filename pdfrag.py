import sys
import json
import os
import logging
from PyPDF2 import PdfReader
from langchain.text_splitter import RecursiveCharacterTextSplitter
from langchain_openai import OpenAIEmbeddings, ChatOpenAI
from langchain_community.vectorstores import FAISS
from langchain.docstore.document import Document
from dotenv import load_dotenv
from langchain_huggingface import HuggingFaceEmbeddings
from db import add_to_collection, retrieve_from_collection, overwriting_chromadb, delete_pdf_from_collection
import tempfile
import shutil
import time
import functools
import boto3
from datetime import datetime
import requests
from io import BytesIO
from docx import Document as DocxDocument
from pptx import Presentation
from pdf2image import convert_from_path
from mistralai import Mistral
from langchain.docstore.document import Document
import camelot
from typing import List
from io import StringIO
import re
import gc
import re
from typing import List, Dict, Any
from langchain_core.documents import Document
from crewai import Agent, Task, Crew
from crewai.tools import BaseTool
from pydantic import BaseModel, Field, PrivateAttr
import random
import logging
import os
from typing import Dict, Any, List, Tuple  # Added Tuple
from openai import OpenAI
# from langchain.tools import BaseTool
from typing import ClassVar, Callable, Dict, Any, List, Tuple
import uuid



# Configure logging
log_file_path = os.path.join(os.path.dirname(__file__), 'app.log')

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        # logging.FileHandler('app.log'),  # Logs to file
        # logging.StreamHandler(sys.stdout)  # Logs to console
        logging.FileHandler(log_file_path)
    ]
)
logger = logging.getLogger(__name__)

logger.info("Starting pdfrag.py")

load_dotenv()
MISTRAL_API_KEY = os.getenv("MISTRAL_API_KEY")
if not MISTRAL_API_KEY:
    raise ValueError("MISTRAL_API_KEY not set in environment variables.")
 
# Initialize Mistral client
client = Mistral(api_key=MISTRAL_API_KEY)

class NamedBytesIO(BytesIO):
    def __init__(self, buffer, name):
        super().__init__(buffer)
        self.name = name

def log_function_status(func):
    @functools.wraps(func)
    def wrapper(*args, **kwargs):
        start_time = time.time()
        logger.info(f"Starting function: {func.__name__}")
        try:
            result = func(*args, **kwargs)
            end_time = time.time()
            logger.info(f"Completed function: {func.__name__} in {end_time - start_time:.2f} seconds")
            return result
        except Exception as e:
            logger.error(f"Error in function {func.__name__}: {str(e)}")
            raise
    return wrapper

# Load environment variables
load_dotenv()   
OPENAI_API_KEY = os.getenv("OPENAI_API_KEY")
if not OPENAI_API_KEY:
    logger.error("OPENAI_API_KEY not found in environment variables")
    raise ValueError("OPENAI_API_KEY not set")

# S3 Configuration
S3_BUCKET_NAME = os.getenv("S3_BUCKET_NAME")   
S3_REGION = os.getenv("AWS_REGION") 
aws_access_key = os.getenv("AWS_ACCESS_KEY_ID")
aws_secret_key = os.getenv("AWS_SECRET_ACCESS_KEY")

# Initialize S3 client if all required environment variables are set
s3_client = None
if S3_BUCKET_NAME and S3_REGION and aws_access_key and aws_secret_key:
    s3_client = boto3.client(
        "s3",
        region_name=S3_REGION,
        aws_access_key_id=aws_access_key,
        aws_secret_access_key=aws_secret_key
    )
    logger.info("S3 client initialized successfully")
else:
    logger.warning("S3 configuration incomplete. S3 functionality will be disabled.")

# Directus configuration
DIRECTUS_URL = os.getenv("DIRECTUS_URL", "http://directus:8055")
HEADERS = {"Content-Type": "application/json"}

@log_function_status
#get file text with camelot old_______________________________________________________
# def get_file_text(file_paths: List[str]) -> List[Document]:
#     """Extract text from PDFs, TXT, DOCX, or PPT files using file paths."""
#     documents = []
#     for file_path in file_paths:
#         filename = os.path.basename(file_path).lower()
        
#         if file_path.lower().endswith('.pdf'):
#             # Extract text with PyPDF2
#             text_data = {"text": []}
#             try:
#                 pdf_reader = PdfReader(file_path)
#                 for page_num, page in enumerate(pdf_reader.pages):
#                     page_text = page.extract_text().strip()
#                     if page_text:
#                         text_data["text"].append({"page": page_num + 1, "content": page_text})
#             except Exception as e:
#                 raise Exception(f"Error extracting text from {filename}: {str(e)}")
 
#             # Extract tables with camelot (with fallback if not available)
#             table_data = {"tables": []}
#             try:
#                 # Try to import camelot-py properly
#                 try:
#                     import camelot.io as camelot
#                     tables = camelot.read_pdf(file_path, pages='all', flavor='lattice')
#                     for i, table in enumerate(tables):
#                         if table.df.size > 0:
#                             table_data["tables"].append({
#                                 "table_id": f"Table {i + 1}",
#                                 "page": table.parsing_report['page'],
#                                 "data": table.df.replace({None: ""}).to_dict(orient='records')
#                             })
#                     if not table_data["tables"]:
#                         tables = camelot.read_pdf(file_path, pages='all', flavor='stream')
#                         for i, table in enumerate(tables):
#                             if table.df.size > 0:
#                                 table_data["tables"].append({
#                                     "table_id": f"Table {i + 1}",
#                                     "page": table.parsing_report['page'],
#                                     "data": table.df.replace({None: ""}).to_dict(orient='records')
#                                 })
#                 except (ImportError, AttributeError):
#                     # If camelot isn't available or working, skip table extraction
#                     pass
#             except Exception as e:
#                 # If table extraction fails, continue with just the text
#                 print(f"Warning: Skipping table extraction for {filename}: {str(e)}")
 
#             combined_data = {
#                 "source": filename,
#                 "text": text_data["text"],
#                 "tables": table_data["tables"]
#             }
#             json_content = json.dumps(combined_data, ensure_ascii=False, indent=2)
#             # Use "source" key instead of "filename" to match what get_text_chunks expects
#             doc = Document(page_content=json_content, metadata={"source": filename})
#             documents.append(doc)
 
#         elif file_path.lower().endswith('.txt'):
#             try:
#                 with open(file_path, 'r', encoding='utf-8') as f:
#                     text_content = f.read().strip()
#                 combined_data = {
#                     "source": filename,
#                     "text": [{"page": 1, "content": text_content}],
#                     "tables": []
#                 }
#                 json_content = json.dumps(combined_data, ensure_ascii=False, indent=2)
#                 doc = Document(page_content=json_content, metadata={"source": filename})
#                 documents.append(doc)
#             except Exception as e:
#                 raise Exception(f"Error extracting text from {filename}: {str(e)}")
 
#         elif file_path.lower().endswith('.docx'):
#             try:
#                 doc = DocxDocument(file_path)
#                 text_content = "\n".join(paragraph.text for paragraph in doc.paragraphs if paragraph.text.strip())
#                 combined_data = {
#                     "source": filename,
#                     "text": [{"page": 1, "content": text_content}],
#                     "tables": []  # DOCX table extraction is complex; consider adding later if needed
#                 }
#                 json_content = json.dumps(combined_data, ensure_ascii=False, indent=2)
#                 doc = Document(page_content=json_content, metadata={"source": filename})
#                 documents.append(doc)
#             except Exception as e:
#                 raise Exception(f"Error extracting text from {filename}: {str(e)}")
 
#         elif file_path.lower().endswith('.ppt') or file_path.lower().endswith('.pptx'):
#             try:
#                 ppt = Presentation(file_path)
#                 text_content = ""
#                 for slide in ppt.slides:
#                     for shape in slide.shapes:
#                         if hasattr(shape, "text"):
#                             text_content += shape.text + "\n"
#                 combined_data = {
#                     "source": filename,
#                     "text": [{"page": 1, "content": text_content.strip()}],
#                     "tables": []  # PPT table extraction is complex; consider adding later if needed
#                 }
#                 json_content = json.dumps(combined_data, ensure_ascii=False, indent=2)
#                 doc = Document(page_content=json_content, metadata={"source": filename})
#                 documents.append(doc)
#             except Exception as e:
#                 raise Exception(f"Error extracting text from {filename}: {str(e)}")
 
#         else:
#             raise Exception(f"Unsupported file type: {filename}")
 
#     return documents

def get_file_text(file_paths: List[str], use_ocr: bool = True, ocr_client=None) -> List[Document]:
    """
    Extract text from PDFs, TXT, DOCX, or PPT files using file paths, using Mistral OCR for PDFs.
    
    Args:
        file_paths: List of file paths to process.
        use_ocr: Must be True for PDFs to use Mistral OCR (default: True).
        ocr_client: Client object for OCR processing (e.g., Mistral OCR client). Required for PDFs.
        
    Returns:
        List of Document objects with plain text content and metadata.
    """
    documents = []
    for file_path in file_paths:
        # filename = os.path.basename(file_path).lower()
        filename = os.path.basename(file_path)
        
        if file_path.lower().endswith('.pdf'):
            if not use_ocr or not ocr_client:
                raise Exception(f"OCR is required for PDF processing, but use_ocr={use_ocr} or ocr_client is None")
            
            try:
                # Convert file to BytesIO for OCR
                with open(file_path, 'rb') as f:
                    file_content = BytesIO(f.read())
                file_content.name = filename
                
                # Upload to OCR client
                uploaded_file = ocr_client.files.upload(
                    file={"file_name": filename, "content": file_content.getvalue()},
                    purpose="ocr"
                )
                signed_url = ocr_client.files.get_signed_url(file_id=uploaded_file.id)
                
                # Process with OCR
                ocr_response = ocr_client.ocr.process(
                    model="mistral-ocr-latest",
                    document={"type": "document_url", "document_url": signed_url.url}
                )
                
                # Extract text from OCR response - but now as a simple string
                full_text = ""
                for page_num, page in enumerate(ocr_response.pages, 1):
                    page_text = page.markdown.strip()
                    if page_text:
                        full_text += page_text + "\n\n"
                
                if full_text:
                    doc = Document(
                        page_content=full_text,
                        metadata={"file_name": filename}
                    )
                    documents.append(doc)


                # Save extracted text for inspection
                with open(f"extracted_{filename}.txt", "w", encoding="utf-8") as text_file:
                    text_file.write(full_text)
                
                # Create Document with the plain text content
                doc = Document(page_content=full_text.strip(), metadata={"filename": filename})
                documents.append(doc)
                
            except Exception as e:
                raise Exception(f"Error extracting text from {filename} with Mistral OCR: {str(e)}")
        
        elif file_path.lower().endswith('.txt'):
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    text_content = f.read().strip()
                doc = Document(page_content=text_content, metadata={"filename": filename})
                documents.append(doc)
            except Exception as e:
                raise Exception(f"Error extracting text from {filename}: {str(e)}")
        
        elif file_path.lower().endswith('.docx'):
            try:
                doc = DocxDocument(file_path)
                text_content = "\n".join(paragraph.text for paragraph in doc.paragraphs if paragraph.text.strip())
                doc = Document(page_content=text_content, metadata={"filename": filename})
                documents.append(doc)
            except Exception as e:
                raise Exception(f"Error extracting text from {filename}: {str(e)}")
        
        elif file_path.lower().endswith('.ppt') or file_path.lower().endswith('.pptx'):
            try:
                ppt = Presentation(file_path)
                text_content = ""
                for slide in ppt.slides:
                    for shape in slide.shapes:
                        if hasattr(shape, "text"):
                            text_content += shape.text + "\n"
                doc = Document(page_content=text_content.strip(), metadata={"filename": filename})
                documents.append(doc)
            except Exception as e:
                raise Exception(f"Error extracting text from {filename}: {str(e)}")
        
        else:
            raise Exception(f"Unsupported file type: {filename}")
    
    return documents

class PDFAnalysisTool(BaseTool):
    name: str = "PDF Content Analyzer"
    description: str = "Analyzes text from a random sample of up to five PDF pages using an LLM to classify content type and detect headers for chunking."
 
    _openai_client = PrivateAttr()
    # func: ClassVar[Callable] = None
    class PDFAnalysisInput(BaseModel):
        text: str = Field(..., description="Text content of the PDF document")
        filename: str = Field(default=None, description="Name of the PDF file")
 
    args_schema: type = PDFAnalysisInput
 
     
    def __init__(self):
        super().__init__()
        self._openai_client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))
        # object.__setattr__(self, 'func', self._run)
 
    def _run(self, text: str, filename: str = None) -> Dict[str, Any]:
        """Analyze PDF by sampling up to five pages from extracted text and classifying with LLM."""
        # Sample up to five pages
        sampled_text = self.sample_pages(text)
        
        # Classify PDF type using LLM
        pdf_type, reasoning = self.classify_pdf_type(sampled_text)
        
        return {
            "pdf_type": pdf_type,
            "text": sampled_text,
            "reasoning": reasoning
        }
 
    def sample_pages(self, text: str, max_pages: int = 8) -> str:
        """Sample up to five pages from extracted text, assuming page breaks are marked by double newlines."""
        if not text.strip():
            logger.warning("Empty text provided for sampling")
            return ""
 
        # Split text into pages (Mistral OCR uses markdown with newlines between pages)
        pages = [p.strip() for p in text.split("\n\n") if p.strip()]
        total_pages = len(pages)
        num_pages = min(total_pages, max_pages) if total_pages > 0 else 0
 
        if num_pages == 0:
            logger.warning("No pages identified in text")
            return text  # Return original text if no pages detected
 
        # Randomly select pages
        selected_indices = random.sample(range(total_pages), num_pages)
        selected_indices.sort()
        selected_pages = [pages[i] for i in selected_indices]
        logger.info(f"Selected random pages for LLM: {selected_indices}")
        return "\n\n".join(selected_pages)
 
    def classify_pdf_type(self, text: str) -> Tuple[str, str]:
        """Classify PDF type using OpenAI GPT model."""
        if not text.strip():
            logger.warning("Empty text provided for classification")
            return "normal", "No text available for classification"
 
        # Truncate text to ~15k words for context window
        max_words = 15000
        words = text.split()
        if len(words) > max_words:
            text = " ".join(words[:max_words])
            logger.info(f"Truncated text to {max_words} words for LLM processing")
        
        prompt = f"""
        You are an expert in classifying PDF documents based on their content. Given the text extracted from a random sample of up to five pages, classify the PDF as one of the following:
        - "Q&A": Contains question-answer pairs, FAQs, or interrogative sentences followed by responses (e.g., "What is X? Y is…" or "Q: … A: …")  or many question and answers written in numbers index.
        - "table-heavy": Contains tabular data, often with delimiters like `|` or aligned columns.
        - "normal": Primarily narrative or descriptive text with few questions or tables.
 
        Ignore headers unless they indicate Q&A content (e.g., "FAQ", "Questions"). If headers like "FAQ" or "Questions" appear, prioritize the following text as Q&A.
 
        Analyze the following text and return a JSON object with:
        - "pdf_type": The classified type ("Q&A", "table-heavy", or "normal").
        - "reasoning": A brief explanation of why you chose this type.
        - "confidence": A confidence score (0.0 to 1.0) for the classification.
 
        Text:
        {text}
 
        Output format:
        {{
            "pdf_type": "<type>",
            "reasoning": "<explanation>",
            "confidence": <float>
        }}
        """
 
        try:
            response = self._openai_client.chat.completions.create(
                model="gpt-4o-mini",
                messages=[{"role": "user", "content": prompt}],
                temperature=0,
                max_tokens=500,
                response_format={"type": "json_object"}
            )
            result = json.loads(response.choices[0].message.content)
            pdf_type = result.get("pdf_type", "normal")
            reasoning = result.get("reasoning", "No reasoning provided")
            confidence = result.get("confidence", 0.5)
 
            if pdf_type not in ["Q&A", "table-heavy", "normal"]:
                logger.warning(f"Invalid pdf_type {pdf_type}, defaulting to normal")
                pdf_type = "normal"
                reasoning = f"Invalid type returned, defaulted to normal: {reasoning}"
 
            logger.info(f"LLM classification: type={pdf_type}, confidence={confidence}, reasoning={reasoning}")
            return pdf_type, reasoning
 
        except Exception as e:
            logger.error(f"LLM classification failed: {str(e)}")
            return "normal", f"Classification failed due to error: {str(e)}"

def create_chunking_agent() -> Agent:
    return Agent(
        role="PDF Chunking Specialist",
        goal="Classify PDF type and chunk content intelligently to preserve semantic context.",
        backstory="""You are an expert in document analysis with a deep understanding of PDF structures.
        You classify PDFs into textbook, Q&A, or table-heavy types and chunk their content to ensure
        topics, questions, or tables remain intact for accurate retrieval.""",
        tools=[PDFAnalysisTool()],
        verbose=True,
        allow_delegation=False
    )

def chunk_normal(text: str, filename: str, min_chunk_size: int = 400, max_chunk_size: int = 2000) -> List[Document]:
    """
    Chunk a normal PDF text with the following rules:
    - New chunks start at headings (# or ## or ###)
    - Tables should never be split
    - Complete topics should remain together
    - Chunks stay within specified size limits
   
    Args:
        text (str): The OCR'd text from the PDF extracted by Mistral OCR
        filename (str): Name of the PDF file
        min_chunk_size (int): Minimum chunk size in characters (default: 100)
        max_chunk_size (int): Maximum chunk size in characters (default: 1000)
   
    Returns:
        List[Document]: List of Document objects with chunked content
    """
    from langchain.schema import Document
    import re
   
    temp_chunks = []
    current_chunk = ""
    lines = text.split('\n')
    i = 0
   
    # Track if we're inside a table
    in_table = False
   
    while i < len(lines):
        line = lines[i]
       
        # Check if this would exceed max size
        if len(current_chunk + line + "\n") > max_chunk_size and not in_table and current_chunk.strip():
            # Don't split if this is a heading (we'll start a new chunk with it)
            if not re.match(r'^#{1,3}\s+', line.strip()):
                temp_chunks.append(current_chunk.strip())
                current_chunk = ""
       
        # Check if this is a heading (start of a new topic)
        if re.match(r'^#{1,3}\s+', line.strip()) and not in_table:
            # If we already have content in the current chunk, save it before starting a new one
            if current_chunk.strip():
                temp_chunks.append(current_chunk.strip())
                current_chunk = ""
           
            # Add the heading to the new chunk
            current_chunk = line + "\n"
       
        # Check if this is the start of a table
        elif line.strip().startswith('|') or (i+1 < len(lines) and lines[i+1].strip().startswith('| :--')):
            # Check if adding the table would exceed max_chunk_size
            table_content = line + "\n"
            table_end = i
           
            # Find the end of the table to calculate its size
            for j in range(i+1, len(lines)):
                if lines[j].strip().startswith('|'):
                    table_content += lines[j] + "\n"
                    table_end = j
                else:
                    break
           
            # If table itself exceeds max_chunk_size, we have to include it anyway (tables shouldn't be split)
            # If current_chunk + table exceeds max_chunk_size, start a new chunk for the table
            if len(current_chunk) > 0 and len(current_chunk) + len(table_content) > max_chunk_size:
                temp_chunks.append(current_chunk.strip())
                current_chunk = table_content
            else:
                current_chunk += table_content
           
            # Skip ahead to after the table
            i = table_end
            in_table = False
       
        # Regular text
        else:
            current_chunk += line + "\n"
       
        i += 1
   
    # Add the last chunk if it has content
    if current_chunk.strip():
        temp_chunks.append(current_chunk.strip())
   
    # Handle edge case: if no chunks were found, create one chunk from the whole text
    if not temp_chunks:
        # If the text is larger than max_chunk_size, split it into approximately equal parts
        if len(text) > max_chunk_size:
            # Calculate how many chunks we need
            num_chunks = (len(text) + max_chunk_size - 1) // max_chunk_size
            chunk_size = len(text) // num_chunks
           
            for i in range(0, len(text), chunk_size):
                end = min(i + chunk_size, len(text))
                temp_chunks.append(text[i:end].strip())
        else:
            temp_chunks.append(text.strip())
   
    # Process chunks to ensure they meet size requirements
    final_chunks = []
    buffer = ""
   
    for chunk in temp_chunks:
        # If the buffer is empty and the chunk is too small, add to buffer
        if not buffer and len(chunk) < min_chunk_size:
            buffer = chunk
        # If the buffer has content and adding this chunk would still be under max size
        elif buffer and len(buffer) + len(chunk) + 1 <= max_chunk_size:
            buffer = buffer + "\n\n" + chunk
        # If buffer has content but adding chunk would exceed max size
        elif buffer:
            final_chunks.append(Document(
                page_content=buffer,
                metadata={"source": filename}
            ))
            # Start new buffer with current chunk if it's small
            if len(chunk) < min_chunk_size:
                buffer = chunk
            else:
                final_chunks.append(Document(
                    page_content=chunk,
                    metadata={"source": filename}
                ))
                buffer = ""
        # No buffer and chunk is large enough
        else:
            final_chunks.append(Document(
                page_content=chunk,
                metadata={"source": filename}
            ))
   
    # Don't forget the last buffer if it has content
    if buffer:
        final_chunks.append(Document(
            page_content=buffer,
            metadata={"source": filename}
        ))
   
    return final_chunks

def chunk_table(text: str, filename: str) -> List[Document]:
    """
    Memory-efficient version of the chunking function
    - New chunks start at headings (# or ## or ###)
    - Tables with headers always have headers repeated when split
    - Maximum chunk size is 3000 characters
    - Minimum chunk size is 300 characters
   
    Args:
        text (str): The OCR'd text from the PDF
        filename (str): Name of the PDF file
   
    Returns:
        List[Document]: List of Document objects with chunked content
    """
    from langchain.schema import Document
    import re
   
    MAX_CHUNK_SIZE = 2000
    MIN_CHUNK_SIZE = 300
   
    # Process text line by line instead of storing all lines in memory
    lines = text.split('\n')
   
    chunks = []
    current_chunk = ""
    i = 0
   
    # Track table state with minimal memory usage
    in_table = False
    current_table_headers = []
   
    # Simplified header detection
    def is_table_header_row(idx):
        if idx + 1 >= len(lines):
            return False
        first_line = lines[idx].strip()
        second_line = lines[idx + 1].strip()
        return (first_line.startswith('|') and
                bool(re.search(r'[a-zA-Z]', first_line)) and
                second_line.startswith('|') and
                (':--' in second_line or '---' in second_line))
   
    while i < len(lines):
        line = lines[i].strip()
       
        # Check if this is a heading
        if re.match(r'^#{1,3}\s+', line) and not in_table:
            if current_chunk.strip():
                chunks.append(Document(
                    page_content=current_chunk.strip(),
                    metadata={"source": filename}
                ))
                current_chunk = ""
            current_chunk = lines[i] + "\n"
       
        # Check if this is the start of a table
        elif line.startswith('|') and not in_table and is_table_header_row(i):
            in_table = True
            # Store headers (reuse list object to save memory)
            current_table_headers = []
           
            # Add header and separator row
            current_table_headers.append(lines[i])
            current_table_headers.append(lines[i+1])
            current_chunk += lines[i] + "\n" + lines[i+1] + "\n"
           
            # Check for Min/Max subheader
            if i+2 < len(lines) and lines[i+2].strip().startswith('|'):
                third_line = lines[i+2].strip()
                if 'Min' in third_line or 'Max' in third_line:
                    current_table_headers.append(lines[i+2])
                    current_chunk += lines[i+2] + "\n"
                    i += 2  # Skip two lines
                else:
                    i += 1  # Skip one line
            else:
                i += 1  # Skip one line
           
            continue
       
        # Process table data rows
        elif in_table and line.startswith('|'):
            # Check if we need to start a new chunk
            if len(current_chunk) + len(line) + 10 > MAX_CHUNK_SIZE:  # Add buffer
                chunks.append(Document(
                    page_content=current_chunk.strip(),
                    metadata={"source": filename}
                ))
                # Start new chunk with headers
                current_chunk = "\n".join(current_table_headers) + "\n"
           
            current_chunk += lines[i] + "\n"
           
            # Check if next line ends the table
            if i+1 >= len(lines) or not lines[i+1].strip().startswith('|'):
                in_table = False
       
        # Regular text
        else:
            if in_table:
                in_table = False
           
            if len(current_chunk) + len(line) + 10 > MAX_CHUNK_SIZE and len(current_chunk) >= MIN_CHUNK_SIZE:
                chunks.append(Document(
                    page_content=current_chunk.strip(),
                    metadata={"source": filename}
                ))
                current_chunk = lines[i] + "\n"
            else:
                current_chunk += lines[i] + "\n"
       
        i += 1
   
    # Add the final chunk
    if current_chunk.strip():
        chunks.append(Document(
            page_content=current_chunk.strip(),
            metadata={"source": filename}
        ))
   
    # Simplified post-processing for small chunks
    i = 0
    while i < len(chunks) - 1:
        if len(chunks[i].page_content) < MIN_CHUNK_SIZE:
            # Try to merge with next chunk
            if len(chunks[i].page_content) + len(chunks[i+1].page_content) <= MAX_CHUNK_SIZE:
                chunks[i+1] = Document(
                    page_content=chunks[i].page_content + "\n\n" + chunks[i+1].page_content,
                    metadata=chunks[i+1].metadata
                )
                chunks.pop(i)
                continue
        i += 1
   
    return chunks

def chunk_qa(text: str, filename: str, section: str = None) -> List[Document]:
    """
    Chunk Q&A text by grouping exactly 2 question-answer pairs per chunk.
    """
    chunks = []
    lines = text.splitlines()
    qa_pairs = []
    current_question = None
    current_answer = []
    min_chunk_size = 10
   
    logger.debug(f"Starting chunk_qa for {filename}, text length: {len(text)}")
   
    try:
        question_pattern = r"^\s*(\d+[\.\)]+)\s+(.+)$"
       
        is_first_question = True
        for i, line in enumerate(lines):
            line = line.strip()
            if not line:
                continue
           
            question_match = re.match(question_pattern, line)
           
            if question_match:
                if current_question and not is_first_question:
                    qa_text = current_question + "\n" + "\n".join(current_answer)
                    if len(qa_text) >= min_chunk_size:
                        qa_pairs.append(qa_text)
               
                current_question = line
                current_answer = []
                is_first_question = False
            else:
                if current_question:
                    current_answer.append(line)
       
        if current_question and current_answer:
            qa_text = current_question + "\n" + "\n".join(current_answer)
            if len(qa_text) >= min_chunk_size:
                qa_pairs.append(qa_text)
       
        if not qa_pairs:
            logger.warning(f"No Q&A pairs identified in {filename}. Text sample: {text[:100]}...")
            return []
       
        logger.info(f"Successfully identified {len(qa_pairs)} Q&A pairs in {filename}")
       
        for i in range(0, len(qa_pairs), 2):
            if i + 1 < len(qa_pairs):
                chunk_content = qa_pairs[i] + "\n\n" + qa_pairs[i+1]
                chunks.append(Document(
                    page_content=chunk_content,
                    metadata={"filename": filename, "type": "Q&A", "section": section, "pair_count": 2}  # Changed 'source' to 'filename'
                ))
            else:
                chunk_content = qa_pairs[i]
                chunks.append(Document(
                    page_content=chunk_content,
                    metadata={"filename": filename, "type": "Q&A", "section": section, "pair_count": 1}  # Changed 'source' to 'filename'
                ))
       
    except Exception as e:
        logger.error(f"Error in chunk_qa for {filename}: {str(e)}", exc_info=True)
        return []
   
    logger.info(f"Completed chunk_qa for {filename}, created {len(chunks)} chunks from {len(qa_pairs)} Q&A pairs")
    return chunks


#old get text chunks with camelot and different format files
# def get_text_chunks(documents: List[Document], user_id: str) -> List[Document]:
#     """Chunk documents and add to ChromaDB with user_id."""
#     text_splitter = RecursiveCharacterTextSplitter(chunk_size=1000, chunk_overlap=250, separators=["\n\n", "\n", ","])
#     all_chunks = []
 
#     for doc in documents:
#         try:
#             # Check if this filename already exists for the user and delete its chunks
#             filename = doc.metadata["filename"]
#             logger.info(f"Checking for existing chunks for {filename} for user {user_id}")
#             overwriting_chromadb(user_id, filename)
 
#             data = json.loads(doc.page_content)
#             text_entries = data.get("text", [])
#             table_entries = data.get("tables", [])
 
#             # Process text
#             if text_entries:
#                 text_content = "\n".join(entry.get("content", "") for entry in text_entries)
#                 if text_content:
#                     text_chunks = text_splitter.create_documents(
#                         texts=[text_content],
#                         metadatas=[{"source": doc.metadata["filename"], "type": "text"}]
#                     )
#                     chunk_texts = [chunk.page_content for chunk in text_chunks]
#                     add_to_collection(chunk_texts, doc.metadata['filename'], user_id)
#                     all_chunks.extend(text_chunks)
 
#             # Process tables
#             for table in table_entries:
#                 table_json = json.dumps(table, ensure_ascii=False)
#                 table_chunk = Document(
#                     page_content=table_json,
#                     metadata={"source": doc.metadata["filename"], "type": "table"}
#                 )
#                 add_to_collection([table_json], doc.metadata['filename'], user_id)
#                 all_chunks.append(table_chunk)
#         except Exception as e:
#             logger.error(f"Error processing {doc.metadata['filename']}: {str(e)}\n{traceback.format_exc()}")
#             raise HTTPException(status_code=500, detail=f"Error processing {doc.metadata['filename']}: {str(e)}")
 
#     return all_chunks

@log_function_status
def get_text_chunks(documents, user_id):
    try:
        # Record start time
        start_time = time.time()
        logger.info("Starting text chunking process")
        
        all_chunks = []
        agent = create_chunking_agent()
        analysis_tool = PDFAnalysisTool()
        
        for doc in documents:
            # Check if metadata exists and has filename
            if not hasattr(doc, 'metadata') or not doc.metadata:
                logger.warning("Document missing metadata")
                # Generate a temporary filename
                filename = f"unnamed_doc_{uuid.uuid4()}"
            else:
                # Try both common key variations
                filename = doc.metadata.get('filename') or doc.metadata.get('file_name')
                if not filename:
                    logger.warning(f"No filename found in metadata: {doc.metadata}")
                    filename = f"unnamed_doc_{uuid.uuid4()}"
            
            # Log what we're working with
            logger.info(f"Processing document with filename: {filename}")
            
            # Don't pass None to overwriting_chromadb
            if filename:
                logger.info(f"Checking for existing chunks for {filename} for user {user_id}")
                overwriting_chromadb(user_id, filename)
            else:
                logger.warning("Skipping overwriting_chromadb due to missing filename")
            
            full_text = doc.page_content
            
            # Initialize chunks as None first
            chunks = None
            
            # Rest of your processing logic...
            logger.debug(f"Running PDFAnalysisTool on {filename}")
            analysis = analysis_tool._run(doc.page_content, filename=filename)
            logger.info(f"Analysis result for {filename}: pdf_type={analysis['pdf_type']}, reasoning={analysis['reasoning']}")
            
            pdf_type = analysis["pdf_type"]
            text = analysis["text"]
            
            # Process based on document type
            if pdf_type == "Q&A":
                logger.info(f"Processing Q&A document {filename} as a whole")
                chunks = chunk_qa(full_text, filename)
                if not chunks:
                    logger.warning(f"Q&A chunking failed for {filename}, falling back to standard chunking")
                    chunks = chunk_normal(full_text, filename)  # Make sure you have this function defined
            elif pdf_type == "table-heavy":
                logger.info(f'processing table document {filename} table heavy')
                chunks = chunk_table(full_text, filename)
                if not chunks:
                    logger.warning(f"table chunking failed for {filename}, falling back to standard chunking")
                    chunks = chunk_normal(full_text, filename)  # Make sure you have this function defined
            else:
                logger.info(f"Processing normal document {filename} as a whole")
                # THIS IS THE MISSING LINE:
                chunks = chunk_normal(full_text, filename)  # Make sure you have this function defined
            
            if not chunks:
                logger.warning(f"No chunks created for {filename}")
                continue
            
            logger.info(f"Created {len(chunks)} chunks for {filename}")
            
            chunk_texts = [chunk.page_content for chunk in chunks]
            add_to_collection(chunk_texts, filename, user_id)
            
            all_chunks.extend(chunks)
        
        # Calculate and log execution time
        end_time = time.time()
        execution_time = end_time - start_time
        logger.info(f"Total chunks created: {len(all_chunks)}")
        logger.info(f"Text chunking process completed in {execution_time:.2f} seconds")
        logger.info("DONEEEEEEEEE")
        return all_chunks
    
    except Exception as e:
        logger.error(f"Error creating text chunks: {str(e)}")
        raise
    
@log_function_status
def format_docs(docs, sources):
    return "\n\n".join(f"Source: {source}\n{doc_text}" for doc_text, source in zip(docs, sources))


@log_function_status
def query_documents(user_question, user_id):

    try:
        logger.info(f"Processing query for user {user_id}")
        
        docs = retrieve_from_collection(user_question,user_id,  top_k=8)
        logger.info("retrival succesfull-----------------------------")
        sources = [doc['metadata'].get('filename', 'Unknown') for doc in docs]
        doc_texts = [doc['document'] for doc in docs]
        context = format_docs(doc_texts, sources)
        logger.info("before conversation history")
       
        logger.info("after conversation history")
        openai_api_key = os.getenv("OPENAI_API_KEY")
     
        logger.info("before asking model")
        model = ChatOpenAI(model="gpt-4o", temperature=0.3)
        
        messages = [
            {
                "role": "system",                
                "content": f"""You are an AI assistant that helps users understand PDF documents. 
                 The following information comes from these PDF files: {', '.join(set(sources))}
                                
                **IMPORTANT: Response Format**  
                - If you find relevant information: **"Sources: [list of PDF filenames, comma-separated]"**  
                - If you don't find relevant information: **"No relevant information found in the provided PDFs."**  
                - After stating the sources, provide a detailed and structured answer.
                **Rules:**  
                - Use **only** the provided context and history.  
                - If not available: **"Answer is not available in the context."**  
                - Perform calculations if needed.  
                - Ask for clarification if unclear."""
            },
            {"role": "user", "content": f"Question: {user_question}\n\nInformation from PDFs:\n{context}"}
        ]
        
        response = model.invoke(messages)
        logger.info(f"Successfully generated response for user {user_id}")
        
        return {"answer": response.content, "sources": sources}
    except Exception as e:
        logger.error(f"Error querying documents: {str(e)}")
        raise


@log_function_status
def upload_to_s3(file_path, user_id, access_token=None):
    """Upload a file to S3 and save metadata to Directus"""
    if not s3_client:
        logger.error("S3 client not initialized. Cannot upload to S3.")
        return {"error": "S3 storage not configured"}
    
    try:
        filename = os.path.basename(file_path)
        s3_key = f"{user_id}/{filename}"  # User-specific folder
        
        logger.info(f"Uploading {filename} to S3 bucket {S3_BUCKET_NAME} at {s3_key}")
        
        with open(file_path, 'rb') as file_data:
            s3_client.upload_fileobj(
                file_data,
                S3_BUCKET_NAME,
                s3_key,
                ExtraArgs={"ContentType": "application/pdf"}
            )
        
        logger.info(f"Successfully uploaded {filename} to S3 at {s3_key}")
        
      
        return {
            "success": True,
            "message": f"Successfully uploaded {filename} to S3",
            "s3_key": s3_key,
            "file_name":filename
        }
    except Exception as e:
        logger.error(f"Error uploading to S3: {str(e)}")
        return {"error": f"Error uploading to S3: {str(e)}"}


@log_function_status
def process_pdfs(file_paths, user_id='default_user', access_token=None):
    try:
        temp_dir = tempfile.mkdtemp()
        processed_file_paths = []
        s3_results = []
        
        logger.info(f"Received file paths: {file_paths}")
        logger.info(f"Type of file_paths: {type(file_paths)}")
        
        # Ensure file_paths is a list
        if not isinstance(file_paths, list):
            file_paths = [file_paths]
        
        for file_path in file_paths:
            file_path = str(file_path).strip()
            logger.info(f"Processing path: {file_path}")
            
            # Detailed file checking - check if exists and is a file
            file_exists = os.path.exists(file_path)
            is_file = os.path.isfile(file_path)
            file_extension = os.path.splitext(file_path.lower())[1]
            
            # Check for supported file extensions
            supported_extensions = ['.pdf', '.txt', '.docx', '.ppt', '.pptx']
            is_supported = file_extension in supported_extensions
            
            logger.info(f"Path exists: {file_exists}")
            logger.info(f"Is file: {is_file}")
            logger.info(f"File extension: {file_extension}")
            logger.info(f"Is supported format: {is_supported}")
            
            # Try to open the file to verify access permissions
            try:
                with open(file_path, 'rb') as f:
                    first_bytes = f.read(10)
                    logger.info(f"Successfully opened file. First bytes: {first_bytes}")
            except Exception as e:
                logger.error(f"Cannot open file: {str(e)}")
            
            if file_exists and is_file and is_supported:
                dest_path = os.path.join(temp_dir, os.path.basename(file_path))
                try:
                    shutil.copy(file_path, dest_path)
                    logger.info(f"Copied {file_path} to {dest_path}")
                    processed_file_paths.append(dest_path)
                    
                    # Upload to S3 if available
                    if s3_client:
                        s3_result = upload_to_s3(file_path, user_id, access_token)
                        s3_results.append(s3_result)
                except Exception as e:
                    logger.error(f"Error copying file: {str(e)}")
            else:
                logger.warning(f"Invalid or unsupported file path: {file_path}")
        
        if not processed_file_paths:
            logger.error("No valid files were processed")
            return {"error": "No valid files provided"}
        
        documents = get_file_text(processed_file_paths,use_ocr=True, ocr_client=client)
        text_chunks = get_text_chunks(documents, user_id)
        # get_vector_store(text_chunks, user_id)
        
        result = {
            "success": True,
            "message": f"Processed {len(processed_file_paths)} files with {len(text_chunks)} total chunks",
            "s3_results": s3_results if s3_results else None
        }
        
        shutil.rmtree(temp_dir, ignore_errors=True)
        return result
    except Exception as e:
        logger.error(f"Error processing files: {str(e)}")
        # Print stack trace for debugging
        import traceback
        logger.error(traceback.format_exc())
        return {"error": str(e), "details": str(e)}

@log_function_status
def download_pdf_from_url(url: str) -> BytesIO:
    """Download a PDF from a URL and return it as a BytesIO object."""
    try:
        logger.info(f"Downloading PDF from URL: {url}")
        response = requests.get(url, stream=True, timeout=10)
        response.raise_for_status()
        
        content_type = response.headers.get('Content-Type', '')
        if 'application/pdf' not in content_type:
            logger.warning(f"URL {url} does not point to a PDF. Content-Type: {content_type}")
        
        pdf_bytes = BytesIO(response.content)
        pdf_bytes.name = url.split('/')[-1] or "downloaded_pdf.pdf"
        logger.info(f"Successfully downloaded PDF: {pdf_bytes.name}")
        return pdf_bytes
    except Exception as e:
        logger.error(f"Error downloading PDF from {url}: {str(e)}")
        raise

@log_function_status
def process_urls(urls, user_id='default_user', access_token=None):
    """Process PDFs from URLs."""
    try:
        if not isinstance(urls, list):
            urls = [urls]
        
        logger.info(f"Processing URLs: {urls}")
        
        pdf_bytes = []
        filenames = []
        s3_results = []
        
        for url in urls:
            try:
                pdf = download_pdf_from_url(url)
                if pdf:
                    filename = pdf.name
                    filenames.append(filename)
                    
                    # Save to temp file
                    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.pdf')
                    temp_file.write(pdf.getvalue())
                    temp_file.close()
                    
                    # Upload to S3 if available
                    if s3_client:
                        s3_key = f"{user_id}/{filename}"
                        s3_client.upload_fileobj(
                            BytesIO(pdf.getvalue()),
                            S3_BUCKET_NAME,
                            s3_key,
                            ExtraArgs={"ContentType": "application/pdf"}
                        )
                        logger.info(f"Successfully uploaded {filename} to S3 at {s3_key}")
                        
                        # Save metadata to Directus
                        # save_pdf_metadata_to_directus(user_id, s3_key, filename, access_token)
                        
                        s3_results.append({
                            "success": True,
                            "filename": filename,
                            "s3_key": s3_key
                        })
                    
                    pdf_bytes.append(BytesIO(pdf.getvalue()))
            except Exception as e:
                logger.error(f"Error processing URL {url}: {str(e)}")
                continue
        
        if not pdf_bytes:
            logger.error("No valid PDFs were downloaded from URLs")
            return {"error": "No valid PDFs downloaded from URLs"}
        
        # Create temp directory for processing
        temp_dir = tempfile.mkdtemp()
        file_paths = []
        
        for i, pdf in enumerate(pdf_bytes):
            file_path = os.path.join(temp_dir, filenames[i])
            with open(file_path, 'wb') as f:
                f.write(pdf.getvalue())
            file_paths.append(file_path)
        
        documents = get_file_text(file_paths)
        text_chunks = get_text_chunks(documents)
        
        result = {
            "success": True,
            "message": f"Processed {len(file_paths)} PDFs from URLs with {len(text_chunks)} total chunks",
            "s3_results": s3_results if s3_results else None
        }
        
        # Clean up
        shutil.rmtree(temp_dir, ignore_errors=True)
        return result
    except Exception as e:
        logger.error(f"Error processing URLs: {str(e)}")
        return {"error": str(e)}
    
def delete_pdf(s3_key: str, filename: str,user_id):
    
    try:
        # Step 1: Delete from S3
        logger.info(f"Deleting {s3_key} from S3 for user {user_id}")
        s3_client.delete_object(Bucket=S3_BUCKET_NAME, Key=s3_key)
        logger.info(f"Successfully deleted {s3_key} from S3")
 
        # Step 2: Delete from ChromaDB
        delete_pdf_from_collection(user_id, filename)
        logger.info(f"Successfully deleted all data for {filename} from ChromaDB for user {user_id}")
 
        return {"message": f"PDF {filename} deleted successfully from S3 and ChromaDB."}
    except Exception as e:
        logger.error(f"Error deleting PDF: {str(e)}")
        raise Exception(status_code=500, detail=f"Error deleting PDF: {str(e)}")


def main():
    # Read input from command line or stdin
    if len(sys.argv) > 1:
        command = sys.argv[1]
        args = sys.argv[2:]
        logger.info(f"Command: {command}")
        logger.info(f"Args: {args}")
    else:
        input_data = sys.stdin.read()
        if not input_data:
            print(json.dumps({"error": "No input provided"}))
            return
        data = json.loads(input_data)
        command = data.get("command")
        args = data.get("args", [])

    # Process commands
    if command == "process_pdfs":
        pdf_paths = args[0] if args else []
        userId = args[1] if len(args) > 1 else "8cb5df8d-e71c-4977-9066-e53d9186c75d"
        
        access_token = args[2] if len(args) > 2 else None
        result = process_pdfs(pdf_paths, userId, access_token)
        print(json.dumps(result))
    
    elif command == "process_urls":
        urls = args[0] if args else []
        userId = args[1] if len(args) > 1 else "default_user"
        access_token = args[2] if len(args) > 2 else None
        result = process_urls(urls, userId, access_token)
        print(json.dumps(result))
    
    elif command == "query":
        question = args[0] if args else ""
        userId = args[1] if len(args) > 1 else "8cb5df8d-e71c-4977-9066-e53d9186c75d"
        access_token = args[2] if len(args) > 2 else None
        result = query_documents(question, userId)
        print(json.dumps(result))
        
    elif command == "health":
        result = {"status": "healthy", "message": "Python script is operational"}
        print(json.dumps(result))

    elif command == "delete_pdf":
        original_filename = args[0] if args else ""
        userId = args[1] if len(args) > 1 else "8cb5df8d-e71c-4977-9066-e53d9186c75d"
        
        try:
            
            s3_key = f"{userId}/{original_filename}"  

            result = delete_pdf(s3_key, original_filename, userId)  # Simulate user dict
            print(json.dumps(result))
        except Exception as e:
            print(json.dumps({"error": str(e), "status_code": 500}))    
        
    else:
        print(json.dumps({"error": f"Unknown command: {command}"}))



if __name__ == "__main__":
    os.makedirs("faiss_indexes", exist_ok=True)
    main()