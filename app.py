import os
#import re
import sqlite3
import pandas as pd
#import numpy as np
#import pytesseract
#import fitz
#from pdf2image import convert_from_path
#import pickle
import datetime
from flask import Flask, request, jsonify, render_template, session, send_file
from flask_session import Session
import io
import threading
import time
import webbrowser

# Import existing chatbot functions here
from chatbot import (
     get_top_k_chunks_from_db,
     generate_answer_with_history,
     #export_conversation_history_to_excel,
     create_db,
     process_folder_into_db,
     get_existing_filenames,
     extract_source
)

# --- Flask app setup ---
app = Flask(__name__)
app.secret_key = os.urandom(24)
app.config["SESSION_TYPE"] = "filesystem"  # Store sessions on filesystem for larger data
app.config["SESSION_PERMANENT"] = False
Session(app)

# Paths (adjust as needed)
folder_path = rf"C:\Users\{os.getlogin()}\OneDrive - MMC\IKS Analytics MarshUS - Warranty\inputs\All files"
db_path = "pdf_chunks3.db"

# Ensure DB and table exist before querying
if not os.path.exists(db_path):
    print("Database not found. Creating new database and table...")
    create_db(db_path)
else:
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

# --- Routes ---

#def get_list(columnname):
#    return sorted(data[columnname].unique().tolist())

@app.route("/")
def index():
    #data = pd.read_excel(r"C:\Users\U1338957\OneDrive - MMC\IKS Analytics MarshUS - Warranty\inputs\data.xlsx")
    #get_list("Coverage Type")
    
    industries = ['Appliance', 'Auto', 'Auto Ecommerce', 'Consumer Electronics', 'Energy / Solar', 'Financial Products', 'Home Warranty', 'Insurance', 'Medical', 'Mobile devices', 'Others', 'Pharmaceutical', 'Retail', 'Retail Ecommerce', 'Telecommunications', 'Utility']
    contexts = ['Attach or Sales Rates', 'Company perception', 'Comparisons', 'Consumer preference', 'Loss Performance', 'Market Trends', 'Market size & projection', 'Others', 'Policy info', 'Pricing', 'Regulatory', 'Sales info', 'Service info', 'Survey', 'Technology use']
    service_offerings = ['Commercial', 'Consumer', 'Education', 'Governmental', 'Others']
    companies = ['AIG', 'APCO', 'ASSURE SOLV', 'After Inc.', 'Allstate', 'AmTrust', 'AmTrust, CNA, Starr, AIG, Arch, Zurich, Assurant, Henry Schein', 'Amazon, Best Buy, Apple, Samsung', 'Arch Insurance Group Inc. (AIGI), ProtectALL, Arch Capital Group Ltd.', 'Assurant', 'Assurant, Bosch', 'Asurion', 'Atos Syntel', 'Axiom Product Administration Inc., Axiom Connected LLC., Amtrust Warranty & Specialty Risk, Sonic Automotive', 'BEECHER CARLSON, HYUNDAI CAPITAL, INC.', 'BSH', 'BowFlex', 'Brown & Brown RS Insurance Services, LLC', 'Brown & Brown RS Insurance Services, LLC  \nCARMAX, INC.', 'CSG Systems International, Inc.', 'Carlisle, Tavant Technologies', 'Centricity', 'Circuitry.ai  \nHendrick Autoguard  \nNationsGuard', 'Cisco', 'Comcast', 'Comcast, Asurion', 'Consline AG', 'Consumer Financial Protection Bureau (CFPB)', 'D&G  Rely Home  Danner Automotive Consulting  Women of Warranty  Global Warranty Innovations', 'Dealers Assurance Company (DAC)', 'Dell EMC', 'Domestic & General USA', 'Electrolux Major Appliances', 'Excela Protect, LLC', 'Ferguson Enterprises, New Leaf Service Contracts, Inc.', 'First American Home Warranty Corporation, Marsh USA, Inc.', 'Frost Brown Todd LLC', 'Global Warranty & Service Contract', 'Global Warranty Innovations', 'Google', 'Google LLC, Marsh USA Inc.', 'Google, Asurion, Marsh', 'Gulf States Financial Services, Inc.', 'Harbor Freight, Marsh', 'Henry Schein', 'Henry Schein, Marsh McLennan', 'Honda and Acura', 'INNOVATIVE AFTERMARKET SYSTEMS', 'ISO ClaimSearch', 'Jim Moran & Associates Inc.', 'KAR Warranty Consulting', 'Kelley Blue Book', 'MR Insights LLC', "Macy's", 'Marsh', 'Marsh Canada Limited, Honda Canada Finance Inc.', 'Marsh McLennan, Sonic Automotive', 'Marsh Risk & Insurance Services, Lucid Group, Inc.', 'Marsh Risk & Insurance Services, Sonic Automotive, Inc.', 'Marsh USA LLC', 'Marsh USA LLC, Henry Schein, Inc.', 'Marsh USA, Inc.  \nBlue Nile, Inc.', 'Marsh USA, LLC  \nSonic Automotive, Inc.', 'Marsh USA, Vroom', 'Meenan Law Firm', 'Meta', 'Meta, AIG, Marsh', 'Meta, Marsh McLennan', 'Mize', 'Mulberry', 'Nationwide Marketing Group', 'Nautilus', 'Nikon', 'Nikon, ProtectAll', 'Nissan Global Reinsurance, Ltd.', 'Not Available', 'Oliver Wyman Actuarial Consulting, Inc.', 'OnPoint Warranty Solutions', 'PCMI', 'Protective Asset Protection', 'RING LLC, Amazon.com Services LLC, MARSH USA LLC\n\n', 'Rely Home, Inc.', 'SAS', 'SFG', 'Safe-Guard Products International, LLC', 'Safeware', 'Samsung', 'Sears Home Services', 'Servify & AmTrust', 'Smart AutoCare', 'Sonic Automotive', 'Starr Indemnity & Liability Company', 'Starr Indemnity & Liability Company, Marsh USA LLC', 'Tavant', 'Thermo King/Ingersoll Rand', 'VectorSolv', 'Vivint', 'Whirlpool Corporation', 'Yamaha', 'pcmicorp.com', 'sd-ize consulting']
    organization_classifications = ['Analysts/consultants', 'Company', 'Distributor/wholesaler', 'Financial Institution', 'Government', 'Industry body', 'Insurance Company', 'Legal or Compliance Group', 'Manufacturer', 'Market Research Firm', 'OEM', 'Others', 'Retailer', 'Software/Technology providers', 'Supplier', 'Vendor']
    coverage_types = ['Accidental Damage', 'Ancillary', 'Any', 'Excess Wear & Tear or EWR', 'Extended Service Contract', 'Extended Warranty', 'Guaranteed Asset Protection or GAP', 'Home Warranty', 'Insurance', 'Limited Warranty', 'Maintenance', 'Manufacturer’s Warranty', 'OEM Warranty', 'Others', 'Road Hazard Tire & Wheel or RHTW', 'Theft', 'Theft & Loss', 'Tire & Wheel or T/W', 'Vehicle Service Contract', 'Warranty']
    
    return render_template("chatbot.html", industries=industries, contexts=contexts, service_offerings=service_offerings, companies=companies, organization_classifications=organization_classifications, coverage_types=coverage_types)

@app.route("/api/chat", methods=["POST"])
def api_chat():
    data = request.get_json()
    question = data.get("question", "").strip()
    summary_option = data.get("summary", "concise")
    filters = data.get("filters", {})

    expected_keys = ["Industry", "Context", "Service Offerings", "Year Range", "Company Name", "Organization Classification", "Coverage Type"]
    for key in expected_keys:
        val = filters.get(key)
        if not isinstance(val, list):
            filters[key] = [""]
    
    print("\n\nFilters:",filters,"\n\n")

    if not question:
        return jsonify({"answer": "Please enter a valid question."})

    # Initialize session conversation history and lists if not present
    if "conversation_history" not in session:
        session["conversation_history"] = []
    if "user_queries" not in session:
        session["user_queries"] = []
    if "answers" not in session:
        session["answers"] = []

    conversation_history = session["conversation_history"]
    user_queries = session["user_queries"]
    answers = session["answers"]

    top_chunks = get_top_k_chunks_from_db(question, db_path=db_path, k=3)

    answer, conversation_history, user_queries, answers = generate_answer_with_history(
        question, top_chunks, conversation_history, filters, user_queries, answers, summary_option=summary_option
    )

    # Update session with new conversation history
    session["conversation_history"] = conversation_history
    session["user_queries"] = user_queries
    session["answers"] = answers

    return jsonify({
        "answer": answer,
        "user_queries": user_queries,
        "answers": answers
    })


@app.route("/api/export_history", methods=["POST"])
def export_history():
    data = request.get_json()
    if not data:
        return jsonify({"error": "No data provided."}), 400

    user_queries = data.get("user_queries", [])
    answers = data.get("answers", [])

    if not user_queries or not answers or len(user_queries) != len(answers):
        return jsonify({"error": "Invalid or missing conversation history data."}), 400

    df = pd.DataFrame({
        "User Queries": user_queries,
        "Answers": answers
    })

    # Extract sources if applicable
    df[['Answers', 'Sources']] = df['Answers'].apply(lambda x: pd.Series(extract_source(x)))
    df['Sources'] = df['Sources'].apply(lambda x: x if x == "" else x)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, index=False)
    output.seek(0)

    filename = f"chat_history_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    return send_file(
        output,
        download_name=filename,
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route("/api/clear_history", methods=["POST"])
def clear_history():
    session.pop("conversation_history", None)
    session.pop("user_queries", None)
    session.pop("answers", None)
    return jsonify({"status": "cleared"})


def run_flask():
    app.run(port=5000)  # Start the Flask server on port 5000


if __name__ == '__main__':
    # Start the Flask server in a separate thread
    threading.Thread(target=run_flask).start()
    
    # Wait a moment to ensure the server is up
    time.sleep(5)
    
    # Open the default web browser to the Flask app
    webbrowser.open_new("http://127.0.0.1:5000/")

"""
if __name__ == "__main__":
    # For production, run behind Gunicorn or uWSGI with HTTPS reverse proxy
    app.run(debug=True, port=5000)
"""