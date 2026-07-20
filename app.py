
import os
import sqlite3
import pandas as pd
from flask import Flask, render_template, request, jsonify, send_file
from textblob import TextBlob
from datetime import datetime

# ==========================
# Flask Configuration
# ==========================
 
app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
DATABASE = "database.db"

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ==========================
# Database Setup
# ==========================

def init_db():

    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS interactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            customer TEXT,
            notes TEXT,
            extracted_product TEXT,
            sentiment TEXT
        )
        """
    )

    conn.commit()
    conn.close()

init_db()

# ==========================
# Product Dictionary
# ==========================

PRODUCT_LABELS = {
    "HDPE": ["HDPE", "HIGH DENSITY POLYETHYLENE"],
    "LLDPE": ["LLDPE", "LINEAR LOW DENSITY POLYETHYLENE"],
    "PP Homo": ["PP HOMO", "POLYPROPYLENE HOMOPOLYMER"],
    "PP Copo": ["PP COPO", "POLYPROPYLENE COPOLYMER"],
    "PVC": ["PVC", "POLYVINYL CHLORIDE"],
    "PTA": ["PTA", "PURIFIED TEREPHTHALIC ACID"],
    "MEG": ["MEG", "MONO ETHYLENE GLYCOL"]
}

# ==========================
# Product Extraction
# ==========================

def extract_product_from_text(text):

    text = str(text).upper()

    found_products = []

    for product, keywords in PRODUCT_LABELS.items():

        for keyword in keywords:

            if keyword in text:

                if product not in found_products:
                    found_products.append(product)

                break

    if found_products:
        return ", ".join(found_products)

    return "None"
# ==========================
# Sentiment Analysis
# ==========================

def get_sentiment(text):

    polarity = TextBlob(str(text)).sentiment.polarity

    if polarity > 0:
        return "Positive"

    elif polarity < 0:
        return "Negative"

    return "Neutral"

# ==========================
# Home Page
# ==========================

@app.route("/")
def index():
    return render_template("index.html")

# ==========================
# Upload Route
# ==========================

@app.route("/upload", methods=["POST"])
def upload_file():

    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]

    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400

    if not file.filename.endswith((".xlsx", ".xls")):
        return jsonify({"error": "Only Excel files allowed"}), 400

    filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        file.filename
    )

    file.save(filepath)

    try:
        df = pd.read_excel(filepath)

    except Exception as e:
        return jsonify({
            "error": f"Excel read failed: {str(e)}"
        }), 400

    required_cols = [
        "customer",
        "interaction notes"
    ]

    df_cols = [
        str(col).lower().strip()
        for col in df.columns
    ]

    missing = [
        col for col in required_cols
        if col not in df_cols
    ]

    if missing:
        return jsonify({
            "error": f"Missing columns: {missing}"
        }), 400

    customer_col = [
        c for c in df.columns
        if c.lower().strip() == "customer"
    ][0]
    notes_col = [
        c for c in df.columns
        if c.lower().strip() == "interaction notes"
    ][0]

    extracted_products = []
    sentiments = []

    conn = sqlite3.connect(DATABASE)
    cursor = conn.cursor()

    for _, row in df.iterrows():

        notes_text = str(row[notes_col])
        print("\nNOTES:")
        print(notes_text)

        product = extract_product_from_text(notes_text)
        print("PRODUCTS:")
        print(product)

        sentiment = get_sentiment(notes_text)

        extracted_products.append(product)
        sentiments.append(sentiment)

        cursor.execute("""
        INSERT INTO interactions(
            customer,
            notes,
            extracted_product,
            sentiment
        )
        VALUES (?, ?, ?, ?)
        """, (
            str(row[customer_col]),
            notes_text,
            product,
            sentiment
        ))

    conn.commit()
    conn.close()

    df["Extracted Product"] = extracted_products
    df["Sentiment"] = sentiments

    # ====================================
    # Product Summary Columns
    # ====================================

    filtered_df = df[
        df["Extracted Product"] != "None"
    ].copy()

    all_products = []

    for products in filtered_df["Extracted Product"]:

        for p in products.split(","):
            all_products.append(p.strip())

    interaction_count = (
        pd.Series(all_products)
        .value_counts()
        .to_dict()
    )

    customer_count = (
    filtered_df["Extracted Product"]
    .value_counts()
    .to_dict()
)

    print(customer_count)
    
    def get_customer_count(products):
       
       if products == "None":
        return 0

       return customer_count.get(products, 0)

    df["Product Customers"] = (
    df["Extracted Product"]
      .apply(get_customer_count)
)

    df["Product Customers"] = (
        df["Extracted Product"]
        .apply(get_customer_count)
    )
    print("\n===== CUSTOMER COUNT =====")
    print(customer_count)

    # -------------------------
    # Product Summary (Sheet 2)
    # -------------------------

    product_summary = pd.DataFrame({
        "Product List": list(interaction_count.keys()),
        "Product Interactions": list(interaction_count.values())
    })

    product_summary["Product Trend"] = (
        product_summary["Product Interactions"]
        .apply(
            lambda x: "High Demand"
            if x >= 3
            else "Low Demand"
        )
    )

    output_filename = (
        datetime.now().strftime("%Y%m%d_%H%M%S_") +
        file.filename
    )

    output_filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        output_filename
    )
    print("\n========== COLUMNS ==========")
    print(df.columns.tolist())

    print("\n========== DATA ==========")
    print(df.head())

    print("Saving File At:")
    print(output_filepath)

    with pd.ExcelWriter(
        output_filepath,
        engine="openpyxl"
    ) as writer:
        # Sheet 1
        df.to_excel(
            writer,
            sheet_name="Customer Analysis",
            index=False
        )

        # Sheet 2
        product_summary.to_excel(
            writer,
            sheet_name="Product Summary",
            index=False
        )

    test_df = pd.read_excel(output_filepath)

    print("\nEXCEL AFTER SAVE:")
    print(test_df.columns.tolist())

    sentiment_count = (
        df["Sentiment"]
        .value_counts()
        .to_dict()
    )

    date_cols = [
        c for c in df.columns
        if c.lower().strip() in ("date", "interaction date")
    ]

    if not filtered_df.empty and date_cols:
        date_col = date_cols[0]
        filtered_df["str_date"] = (
            filtered_df[date_col]
            .astype(str)
        )

        trend_df = (
            filtered_df
            .groupby(
                ["str_date", "Extracted Product"]
            )
            .size()
            .unstack(fill_value=0)
        )

        trend_data = {
            "dates": trend_df.index.tolist(),
            "series": {
                col: trend_df[col].tolist()
                for col in trend_df.columns
            }
        }
    else:
        trend_data = {
            "dates": [],
            "series": {}
        }

    return jsonify({
        "success": True,
        "download_url": f"/download/{output_filename}",
        "metrics": {
            "interaction_count": interaction_count,
            "customer_count": customer_count,
            "sentiment_count": sentiment_count,
            "trend": trend_data
        }
    })

# ==========================
# Download Route
# ==========================

@app.route("/download/<filename>")
def download_file(filename):

    filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        filename
    )

    return send_file(
        filepath,
        as_attachment=True,
        download_name=filename
    )
# ==========================
# Run App
# ==========================

if __name__ == "__main__":
    print("Starting Product Analysis Dashboard...")
    app.run(debug=True)

