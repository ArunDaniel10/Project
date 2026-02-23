import os
import pdfplumber
import pandas as pd

# 📁 Folder containing invoices
FOLDER_PATH = "path of the folder located"
EXCEL_FILE = os.path.join(FOLDER_PATH, "invoice_details.xlsx")

# Ask vendor names once
vendors = [v.strip().lower() for v in input("Enter vendor names (comma separated): ").split(",")]

data = []

# -----------------------------
# Extract text from digital PDF
# -----------------------------
def extract_text_from_pdf(path):
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


# -----------------------------
# Detect Vendor
# -----------------------------
def find_vendor(text):
    lower_text = text.lower()
    for v in vendors:
        if v in lower_text:
            return v.title()
    return "Unknown Vendor"


# -----------------------------
# Detect Invoice Number
# -----------------------------
def find_invoice_number(text):
    keywords = ["invoice no", "invoice number", "invoice ", "bill no"]

    for line in text.split("\n"):
        lower_line = line.lower()

        for key in keywords:
            if key in lower_line:
                if ":" in line:
                    return line.split(":")[-1].strip()
                else:
                    return line.split()[-1].strip()

    return "UnknownINV"


# -----------------------------
# Detect Invoice Date
# -----------------------------
def find_date(text):
    for line in text.split("\n"):
        if "date" in line.lower():
            words = line.replace(":", " ").split()
            for word in words:
                if "/" in word or "-" in word:
                    return word
    return "UnknownDate"


# -----------------------------
# Detect Total Amount
# -----------------------------
def find_amount(text):
    keywords = ["grand total", "total amount", "amount due", "total"]

    for line in text.split("\n"):
        lower_line = line.lower()

        for key in keywords:
            if key in lower_line:
                numbers = [w for w in line.split() if any(c.isdigit() for c in w)]
                if numbers:
                    return numbers[-1].replace(",", "")
    return "UnknownAmount"


# -----------------------------
# Detect GST Numbers
# -----------------------------
def find_gst_numbers(text):
    words = text.split()

    gst_list = []
    for word in words:
        word = word.strip()
        if len(word) == 15 and word[:2].isdigit() and word[-1].isalnum():
            gst_list.append(word)

    return list(set(gst_list))


def find_buyer_seller_gst(text):
    seller = "Unknown"
    buyer = "Unknown"

    lines = text.split("\n")

    for line in lines:
        gst_numbers = find_gst_numbers(line)

        if gst_numbers:
            context = line.lower()

            if "supplier" in context or "seller" in context or "vendor" in context or "gstin" in context:
                seller = gst_numbers[0]

            elif "bill to" in context or "ship to" in context or "buyer" in context or "customer" in context:
                buyer = gst_numbers[0]

            elif seller == "Unknown":
                seller = gst_numbers[0]
            else:
                buyer = gst_numbers[0]

    return seller, buyer


# -----------------------------
# Process all PDFs
# -----------------------------
for file in os.listdir(FOLDER_PATH):

    if not file.lower().endswith(".pdf"):
        continue

    print("Processing:", file)

    path = os.path.join(FOLDER_PATH, file)

    # Extract text
    text = extract_text_from_pdf(path)

    vendor = find_vendor(text)
    invoice_no = find_invoice_number(text)
    date = find_date(text)
    amount = find_amount(text)
    seller_gst, buyer_gst = find_buyer_seller_gst(text)

    # Rename file safely
    new_name = f"{invoice_no}.pdf"
    new_path = os.path.join(FOLDER_PATH, new_name)

    counter = 1
    while os.path.exists(new_path):
        new_name = f"{invoice_no}_{counter}.pdf"
        new_path = os.path.join(FOLDER_PATH, new_name)
        counter += 1

    os.rename(path, new_path)

    data.append([
        vendor,
        invoice_no,
        date,
        amount,
        seller_gst,
        buyer_gst,
        new_name
    ])

# -----------------------------
# Save to Excel
# -----------------------------
df = pd.DataFrame(data, columns=[
    "Vendor Name",
    "Invoice Number",
    "Invoice Date",
    "Total Amount",
    "Seller GST",
    "Buyer GST",
    "File Name"
])

df.to_excel(EXCEL_FILE, index=False)

print("\n Finished! Excel created:")
print(EXCEL_FILE)
