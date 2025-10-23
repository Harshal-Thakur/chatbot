import os
import re
import sqlite3
import pandas as pd
import numpy as np
import pytesseract
import pdfplumber
import fitz
from pdf2image import convert_from_path
import pickle
import base64
import datetime

import nltk
from nltk.tokenize import sent_tokenize

# === AzureOpenAI and Embeddings Setup ===
from openai import AzureOpenAI
from langchain_openai import AzureOpenAIEmbeddings
from tenacity import retry, stop_after_attempt, wait_random_exponential # for exponential backoff

import comtypes.client
from comtypes import client
from pptxtopdf import convert
import pythoncom

nltk.download("punkt")

pytesseract.pytesseract.tesseract_cmd=rf'C:\Users\{os.getlogin()}\OneDrive - MMC\WW - Testing\Tesseract-OCR\tesseract.exe'

# Initialize AzureOpenAI LLM client
llm = AzureOpenAI(
    azure_deployment="mmc-tech-gpt-41-mini-1m-2025-04-14",
    api_key="556c5451-6ef4-40de-baf6-4fe4333269f5-3db037e1-7f0b-4e26-863f-a376d8374d1e",
    azure_endpoint="https://stg1.mmc-dallas-int-non-prod-ingress.mgti.mmc.com/coreapi/openai/v1",
    api_version="2025-04-14",
)


@retry(wait=wait_random_exponential(min=1, max=60), stop=stop_after_attempt(6))
def chat_completion(messages, model, temperature=0):
    response = llm.chat.completions.create(
        model=model,
        messages=messages,
        max_tokens=2000,
        temperature=temperature
    )
    return response.choices[0].message.content

# Initialize AzureOpenAIEmbeddings
embeddings = AzureOpenAIEmbeddings(
    deployment="mmc-tech-text-embedding-ada-002",
    model="text-embedding-ada-002",
    openai_api_version="2025-04-14",
    azure_endpoint="https://stg1.mmc-dallas-int-non-prod-ingress.mgti.mmc.com/coreapi/openai/v1",
    openai_api_key="556c5451-6ef4-40de-baf6-4fe4333269f5-3db037e1-7f0b-4e26-863f-a376d8374d1e"
)

# === PDF Text Extraction ===
r"""
def extract_text_from_pdf(pdf_path):
    text = ""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
        
        if len(text.strip()) > 100:
            return text.strip()
    except Exception as e:
        print(f"Text-based extraction failed for {pdf_path}: {e}")
    
    print(f"OCR fallback for scanned PDF: {pdf_path}")
    pages = convert_from_path(pdf_path, poppler_path=rf'C:\Users\{os.getlogin()}\OneDrive - MMC\WW - Testing\Release-24.02.0-0\poppler-24.02.0\Library\bin')
    for page in pages:
        #gray = page.convert("L")
        #text += pytesseract.image_to_string(gray) + "\n"
        text += pytesseract.image_to_string(page) + "\n"
    return text.strip()
"""
def extract_text_from_pdf(pdf_path):
    text = ""
    try:
        # Open the PDF with fitz
        doc = fitz.open(pdf_path)
        for page_num in range(len(doc)):
            page = doc.load_page(page_num)
            page_text = page.get_text()
            if page_text:
                text += page_text + "\n"
        doc.close()

        # If extracted text is sufficiently long, return it
        if len(text.strip()) > 100:
            return text.strip()
    except Exception as e:
        pass
        #print(f"Text-based extraction failed for {pdf_path}: {e}")

    # OCR fallback for scanned PDFs
    #print(f"OCR fallback for scanned PDF: {pdf_path}")
    pages = convert_from_path(pdf_path, poppler_path=rf'C:\Users\{os.getlogin()}\OneDrive - MMC\WW - Testing\Release-24.02.0-0\poppler-24.02.0\Library\bin')
    for page in pages:
        text += pytesseract.image_to_string(page) + "\n"
    return text.strip()


def extract_text_from_excel(excel_path):
    text = ""
    xls = pd.ExcelFile(excel_path)
    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name, dtype=str)  # Read sheet as strings
        # Fill NaNs with empty string
        df = df.fillna('')
        # Join each row's cells into a single string
        row_texts = df.astype(str).agg(' '.join, axis=1)
        # Convert the Series to string type explicitly before using str.cat
        row_texts = row_texts.astype(str)
        # Concatenate all rows into one string separated by spaces
        sheet_text = row_texts.str.cat(sep=' ')
        text += f"Sheet: {sheet_name}\n{sheet_text}\n\n"
    return text.strip()

def convert_word_to_pdf(input_file):
    word = client.CreateObject('Word.Application')
    word.Visible = False
    doc = word.Documents.Open(input_file)
    
    # Save the PDF in the same directory as the input file
    pdf_file = os.path.join(os.path.dirname(input_file), os.path.basename(input_file).rsplit('.', 1)[0] + '.pdf')
    doc.SaveAs(pdf_file, FileFormat=17)  # 17 is the file format for PDF
    doc.Close()
    word.Quit()

def convert_pptx_to_pdf(input_dir, output_dir):
    pythoncom.CoInitialize()
    try:
        #print("Trying to convert PPT to PDF...")
        convert(input_dir, output_dir)
    finally:
        pythoncom.CoUninitialize()


# === Chunking ===
def chunk_text(text, max_chunk_size=2000, overlap_sentences=3):
    """
    Splits text into semantically coherent chunks based on paragraphs and sentences.
    Each chunk aims to be close to max_chunk_size characters without breaking sentences.
    Consecutive chunks overlap by `overlap_sentences` sentences.
    """
    paragraphs = [p.strip() for p in text.split('\n\n') if p.strip()]
    chunks = []
    current_chunk = ""
    current_sentences = []

    for para in paragraphs:
        sentences = sent_tokenize(para)
        for sentence in sentences:
            # Check if adding this sentence exceeds max_chunk_size
            if len(current_chunk) + len(sentence) + 1 > max_chunk_size:
                if current_chunk:
                    chunks.append(current_chunk.strip())
                # Prepare overlap sentences for next chunk
                overlap = current_sentences[-overlap_sentences:] if len(current_sentences) >= overlap_sentences else current_sentences
                # Start new chunk with overlap sentences
                current_chunk = " ".join(overlap) + " " + sentence if overlap else sentence
                current_sentences = overlap + [sentence]
            else:
                # Add sentence to current chunk
                if current_chunk:
                    current_chunk += " " + sentence
                else:
                    current_chunk = sentence
                current_sentences.append(sentence)

        # Add paragraph break as newline if needed
        if current_chunk and not current_chunk.endswith('\n'):
            current_chunk += "\n"

    # Add any remaining chunk
    if current_chunk.strip():
        chunks.append(current_chunk.strip())

    return chunks

# === SQLite Setup ===
def create_db(db_path):
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute('''
    CREATE TABLE IF NOT EXISTS chunks (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        filename TEXT,
        chunk TEXT,
        embedding BLOB,
        type TEXT
    )
    ''')
    conn.commit()
    return conn

# === Store Chunks with Embeddings ===
def store_chunks(conn, filename, chunks, type_value):
    c = conn.cursor()
    for chunk in chunks:
        # Use AzureOpenAIEmbeddings to embed chunk
        embedding = embeddings.embed_documents([chunk])[0]  # returns list of floats
        emb_blob = pickle.dumps(embedding)
        c.execute('INSERT INTO chunks (filename, chunk, embedding, type) VALUES (?, ?, ?, ?)', 
                  (filename, chunk, emb_blob, type_value))
    conn.commit()


def update_chunk_and_embedding(conn, chunk_id, new_chunk):
    """
    Update the 'chunk' and 'embedding' fields in the 'chunks' table for the given chunk_id.

    Parameters:
    - conn: sqlite3.Connection object
    - chunk_id: int, the ID of the row to update
    - new_chunk: str, the new chunk text to store and embed
    """
    c = conn.cursor()
    # Generate embedding for the new chunk using embeddings object
    embedding = embeddings.embed_documents([new_chunk])[0]  # list of floats
    emb_blob = pickle.dumps(embedding)

    # Update the row with the new chunk and embedding
    c.execute('UPDATE chunks SET chunk = ?, embedding = ? WHERE id = ?', (new_chunk, emb_blob, chunk_id))
    conn.commit()


# === Load PDFs into DB ===
def process_folder_into_db(folder_path, db_path, existing_files=None):
    if existing_files is None:
        existing_files = set()
        
    conn = create_db(db_path)

    for root, dirs, files in os.walk(folder_path):
        # Skip the sub-folder named "All Files Combined"
        # Remove it from dirs so os.walk won't traverse into it
        if "All Files Combined" in dirs:
            dirs.remove("All Files Combined")
        
        #convert_pptx_to_pdf(root, root)

        # Immediate parent folder name for files in this root
        parent_folder_name = os.path.basename(root)
        
        
        
        for filename in files:
            if filename in existing_files:
                #print(f"Skipping already processed file: {filename}")
                continue

            text = None
            full_path = os.path.join(root, filename)
            #print(f"📄 Processing: {filename} in folder: {parent_folder_name}")
            
            #if filename.lower().endswith('.doc') or filename.lower().endswith('.docx'):
            #    convert_word_to_pdf(filename)
            if filename.lower().endswith('.xls') or filename.lower().endswith('.xlsx'):
                try:
                    text = extract_text_from_excel(full_path)
                except:
                    print(f"Unable to process {filename}")
                    continue
            if filename.lower().endswith('.pdf'):
                text = extract_text_from_pdf(full_path)
            # Add other file types if needed

            if text:
                chunks = chunk_text(text)
                store_chunks(conn, filename, chunks, type_value=parent_folder_name)
            else:
                print(f"No text extracted from {filename}, skipping.")
    conn.close()

# === Query Top-K Chunks Using Cosine Similarity ===
def cosine_similarity(a, b):
    return np.dot(a, b) / (np.linalg.norm(a) * np.linalg.norm(b) + 1e-10)

def get_top_k_chunks_from_db(question, db_path,  k=3):
    # Embed the question using AzureOpenAIEmbeddings
    query_embedding = embeddings.embed_query(question)  # returns list of floats
    query_embedding = np.array(query_embedding)
    
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute('SELECT chunk, embedding, filename FROM chunks')
    results = []
    
    for row in c.fetchall():
        chunk, emb_blob, filename = row
        embedding = pickle.loads(emb_blob)
        embedding = np.array(embedding)
        score = cosine_similarity(query_embedding, embedding)
        #print("\n\n{chunk}\n\n")
        results.append((score, chunk.replace("","NO").replace("","YES"), filename))
        
    conn.close()
    results.sort(reverse=True, key=lambda x: x[0])
    return results[:k]

# === GPT Answer Generation using AzureOpenAI with conversation history ===
def generate_answer_with_history(question, context_chunks, conversation_history, filters, user_queries, answers, summary_option="concise", max_history_length=50):
    system_prompt = """
        You are an actuarial and insurance bot working for Marsh.
        You will be given a user query and relevant chunks to answer that query.
        Please make sure that you build your answer from the context provided itself.
        The answers should be 2 paragraphs long if possible, the answers should be detailed.
        
        If you don't know, say 'I don't know.'
        Also, if there are greeting questions like 'Hi', 'Hello', 'Good morning', etc, then reply accordingly.
        
        Based on the chunks, build an answer such that it caters to the insurance domain.
        Remember that the answer you provide is going to be read by business professionals.
        You should give a response that can answer the why and how of the text.
        Do not make your own assumptions. The answer should be of minimum 3-4 sentences.
        
        If the answer to the user query is present in multiple parts/sources of the prompt/text provided, then show answers of all of those in different sentences.
        The source document name should be at the very end of the final answer inside parentheses. If multiple sources, show both ath the end inside the same parentheses. E.g. (Source: DOCUMENT_NAME1; DOCUMENT_NAME2)
        For e.g. if the question is "How many employees are there at Asurion?", and if it present in multiple parts of the context, then show them both in the answer separately.
        E.g. There is "23000 Employees" for YEAR ABC and "16000 Employees" for YEAR XYZ present in multiple parts of the same context, then show both the information of both the years separately.
        
        Feel free to show information from multiple context chunks with different similarity scores. Some text might be jumbled up because of OCR, so understand the text precisely.
        
        Also, there will be "Filters" dictionary in the user content included. Each key of that dictionary has it's value as a Python List, which can have one or more elements in it.
        Below are definition of each of the keys in that dictionary:
        1. Industry: Industry body for which you would like to search the warranty nuggets.
        2. Context: Context summarizes key aspects of warranty data and insights, including sales, market dynamics, consumer behavior, company reputation, regulations, technology, policies, surveys, comparisons, trends, expert quotes, and pricing.
        3. Service Offerings: Service offerings refer to the specific services a company provides to its customers to meet their needs or solve particular problems. They represent the value propositions that businesses deliver through various service products or solutions.
        4. Year Range: Year range for which the information is required. (e.g. 2015-1025)
        5. Company Name: Company for which you would like to search the warranty nuggets.
        6. Organization Classification: Organization Classification categorizes entities involved in warranty policies and management.
        7. Coverage Type: Coverage Type refers to the specific category or scope of protection provided under a warranty or insurance policy.
        If all or any of the above keys have empty or blank values, don't apply that filter.
        If there is an "Year Range" in the filter, then strictly show results from that year range only.
        If the year range is for e.g. 2020-2025, then from that range data only. If 2020-2020, then from the same year.

        IMPORTANT: Use the conversation history to resolve ambiguous or follow-up questions.
        For example, if the user says "elaborate about it more," understand what "it" refers to from previous messages.
        Maintain context and continuity throughout the conversation.
        
        Also, the answers are going to be displayed on the HTML page, not Python terminal.
    """

    # Format filters nicely for prompt
    filters_str = "\n".join(f"{key}: {', '.join(value) if value else 'None'}" for key, value in filters.items())

    # Add system prompt only once at the start of the conversation
    if not conversation_history:
        conversation_history.append({"role": "system", "content": system_prompt})

    if summary_option == "detailed":
        prompt = "Please provide a very detailed summarized answer to the following. It should be of 3 paragraphs.\n\n"
    else:
        prompt = ""

    # Prepare context from chunks
    context = "\n\n".join([f"From {source}:\n{chunk}" for _, chunk, source in context_chunks])
    prompt += f"Context:\n{context}\n\nFilters:\n{filters_str}\n\nQuestion: {question} (For Years in Range {filters['Year Range']})\nAnswer:"

    # Append the current user question with context
    conversation_history.append({"role": "user", "content": prompt})

    # Optionally trim conversation history to last max_history_length messages to stay within token limits
    if len(conversation_history) > max_history_length:
        # Keep system prompt and last (max_history_length - 1) messages
        conversation_history = [conversation_history[0]] + conversation_history[-(max_history_length - 1):]

    # Get assistant response
    #answer = chat_completion(conversation_history, model="mmc-tech-gpt-4o-mini-128k-2024-07-18", temperature=0)
    answer = chat_completion(conversation_history, model="mmc-tech-gpt-41-mini-1m-2025-04-14", temperature=0)
    
    user_queries.append(question)
    answers.append(answer)

    # Append assistant response to history
    conversation_history.append({"role": "assistant", "content": f"Previous Question: {question}.\n\nPrevious Answer: {answer}"})
    
    """
    print("Context Chunks:\n")
    for i in context_chunks:
        print("\n",i,"\n")
    
    print("Context:\n",context,"\n")
    """
        
    return answer, conversation_history, user_queries, answers

"""
def extract_source(answer_text):
    # Regex to find all (Source: ... ) occurrences
    #pattern = r'\(Source:[^)]+\)\s*$'
    pattern = r'\(Source:[^)]+?\.[Pp][Dd][Ff][^)]+?\)\.?$'
    sources = re.findall(pattern, answer_text)
    # Join all sources found, separated by semicolon if multiple
    source_str = "; ".join(sources) if sources else ""
    source_str = source_str.replace("(","").replace(").","").replace(")","").replace("Sources:","").replace("Source:","").strip()
    # Remove all source occurrences from answer text
    cleaned_answer = re.sub(pattern, '', answer_text).strip()
    # Also remove any trailing whitespace or newlines left after removal
    cleaned_answer = re.sub(r'\s+\n', '\n', cleaned_answer)
    cleaned_answer = re.sub(r'\n\s+', '\n', cleaned_answer)
    return cleaned_answer, source_str
"""
def extract_source(answer_text):
    source_str = ""
    cleaned_answer = answer_text

    source_start = cleaned_answer.rfind("(Source:")
    if source_start != -1:
        # Extract main text before source
        main_text = cleaned_answer[:source_start].rstrip()

        # Parse to find matching closing parenthesis for the (Source: opening
        pos = source_start + 1  # position after '('
        open_parens = 1
        while pos < len(cleaned_answer) and open_parens > 0:
            if cleaned_answer[pos] == '(':
                open_parens += 1
            elif cleaned_answer[pos] == ')':
                open_parens -= 1
            pos += 1

        source_end = pos  # position after matching ')'

        # Extract source text inside parentheses
        source_text = cleaned_answer[source_start + 1:source_end - 1].strip()  # exclude '(' and ')'

        # Clean source text by removing "Source:" or "Sources:" prefix if present
        if source_text.lower().startswith("source:"):
            source_text = source_text[len("source:"):].strip()
        elif source_text.lower().startswith("sources:"):
            source_text = source_text[len("sources:"):].strip()

        source_str = source_text
        cleaned_answer = main_text
    else:
        cleaned_answer = cleaned_answer.strip()

    # Clean trailing whitespace/newlines inside cleaned_answer
    cleaned_answer = "\n".join(line.rstrip() for line in cleaned_answer.splitlines())

    return cleaned_answer, source_str


def export_conversation_history_to_excel(user_queries, answers, output_excel_path):

    # Create DataFrame
    df = pd.DataFrame({
        "User Queries": user_queries,
        "Answers": answers
    })
    
    # Apply extraction to the DataFrame
    df[['Answers', 'Sources']] = df['Answers'].apply(lambda x: pd.Series(extract_source(x)))
    # Optional: Add "(Source: ...)" prefix to Source column if you want it exactly like that
    df['Sources'] = df['Sources'].apply(lambda x: x if x == "" else x)
    
    # Save to Excel
    df.to_excel(output_excel_path, index=False)
    print(f"Conversation history exported to {output_excel_path}")


# === Main Chatbot Logic with conversation history ===
def chatbot_with_history(folder_path, db_path):
    global conversation_history, user_queries, answers
    if not os.path.exists(db_path):
        #print("📥 First-time setup: loading PDFs into SQLite DB...")
        process_folder_into_db(folder_path, db_path)
    else:
        #print("✅ SQLite DB already exists. Skipping PDF reprocessing.")
        pass
    
    #print("\n💬 Ask questions based on the PDF documents.\n")

    conversation_history = []  # Initialize empty conversation history
    user_queries = []
    answers = []

    while True:
        """
        industry = ["Appliance"]
        context = ["Survey"]
        service_offerings = ["Commercial"]
        year_range = ["2015-2025"]
        company_name = ["Asurion"]
        organization_classification = ["Company"]
        coverage_type = ["Any"]
        """
        
        industry = [""]
        context = [""]
        service_offerings = [""]
        year_range = [""]
        company_name = [""]
        organization_classification = [""]
        coverage_type = [""]
        
        filters = {"Industry": industry,
                   "Context": context,
                   "Service Offerings": service_offerings,
                   "Year Range": year_range,
                   "Company Name": company_name,
                   "Organization Classification": organization_classification,
                   "Coverage Type": coverage_type}
        
        question = input("❓ Your question (or 'exit'): ")
        if question.lower() in ['exit', 'quit']:
            print("👋 Goodbye!")
            export_conversation_history_to_excel(user_queries, answers, f"{os.getlogin()}_chat_history_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            break
        
        top_chunks = get_top_k_chunks_from_db(question, db_path=db_path, k=3)
        answer, conversation_history, user_queries, answers = generate_answer_with_history(question, top_chunks, conversation_history, filters, user_queries, answers)
        print("💬 Answer:", answer, "\n")



def get_existing_filenames(db_path):
    conn = sqlite3.connect(db_path)
    c = conn.cursor()
    c.execute("SELECT DISTINCT filename FROM chunks")
    rows = c.fetchall()
    conn.close()
    return set(row[0] for row in rows)


r"""
# === Run the Bot with conversation history ===
if __name__ == "__main__":
    folder_path = rf"C:\Users\{os.getlogin()}\OneDrive - MMC\IKS Analytics MarshUS - Warranty\inputs\All files"
    db_path = "pdf_chunks3.db"

    # Ensure DB and table exist before querying
    if not os.path.exists(db_path):
        print("Database not found. Creating new database and table...")
        create_db(db_path)
    else:
        # Even if DB file exists, ensure table exists (optional safety)
        conn = sqlite3.connect(db_path)
        c = conn.cursor()
        c.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='chunks'")
        if not c.fetchone():
            print("Table 'chunks' not found in DB. Creating table...")
            create_db(db_path)
        conn.close()

    # Now safe to get existing files
    existing_files = get_existing_filenames(db_path)

    # Process only new files
    process_folder_into_db(folder_path, db_path, existing_files=existing_files)

    # Start chatbot
    chatbot_with_history(folder_path, db_path)
"""

r"""
# Check DB
db_path = r"C:\Users\U1338957\OneDrive - MMC\IKS Analytics MarshUS - WW - Testing\pdf_chunks3.db"
conn = sqlite3.connect(db_path)
c = conn.cursor()
c.execute("SELECT * FROM chunks where filename LIKE '01 YamahaQBR_20240930.pdf';")
rows = c.fetchall()
df = pd.DataFrame(rows, columns=['id','filename', 'chunk', 'embedding', 'type'])
conn.close()


conn = sqlite3.connect(db_path)
chunk_id = ID
new_chunk_text = '''
TEXT HERE
'''
update_chunk_and_embedding(conn, chunk_id, new_chunk_text)
conn.close()

"""
