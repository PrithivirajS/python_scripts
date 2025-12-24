import os
import pdfplumber
import re
import pandas as pd

# Set the folder containing PDFs
folder_path = r'C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\python\Invoice_script'

# Regex patterns for extracting Invoice Number and Amount Payable
invoice_regex = re.compile(r'Invoice\s*Number[:\s]*([A-Za-z0-9\-\/]+)', re.IGNORECASE)

print ('invoice_regex')
# amount_regex = re.compile(r'Amount\s*Payable[:\s]*[\₹$¥€]?([0-9,]+\.\d{2})', re.IGNORECASE)

amount_regex = re.compile(r'Amount(?:\s*Due|\s*Payable)?[:\s\-]*[\₹$€£]?([0-9,]+(?:\.\d{2})?)', re.IGNORECASE)

print ('amount_regex')

# Storage for the extracted data
records = []

for filename in os.listdir(folder_path):
    if filename.lower().endswith('.pdf'):
        pdf_path = os.path.join(folder_path, filename)
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
            
            invoice_match = invoice_regex.search(text)
            print ('invoice_match')
            amount_match = amount_regex.search(text)
            print ('amount_match')

            invoice_number = invoice_match.group(1) if invoice_match else 'Not Found'
            amount_payable = amount_match.group(1) if amount_match else 'Not Found'

            # Save the record
            records.append({
                'File Name': filename,
                'Invoice Number': invoice_number,
                'Amount Payable': amount_payable
            })

# Create DataFrame and export to Excel
# df = pd.DataFrame(records)
# output_path = os.path.join(folder_path, 'invoice_data.xlsx')
# df.to_excel(output_path, index=False)
# print(f"Extracted data saved to {output_path}")
