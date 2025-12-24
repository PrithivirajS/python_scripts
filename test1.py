import pandas as pd
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from email.mime.text import MIMEText
from email.message import EmailMessage
from datetime import date, timedelta
import os

# 1. Set local path for the Excel file
excel_path = r"C:\Users\Prithiv\OneDrive - Nandus Foods Pvt Ltd\Desktop\Network_Downtime_status.xlsx"  # Update this path
print(os.path.exists(excel_path))  # Should print True if the file is there

# 2. OPTIONAL: Read and print (not required for sending, but for checks)
df = pd.read_excel(excel_path)  # This will confirm file is accessible and readable
# print (df)
# print("File loaded, preview:")
# print(df.head())

def highlight_nonempty(val):
    if pd.notna(val) and val != '':
        return 'background-color: yellow'
    else:
        return ''

excel_file = 'Network_Downtime_status.xlsx'       # Replace with your file name
sheet_name = 'Sheet1'            # Replace with your sheet name (optional)
df = pd.read_excel(excel_file, sheet_name=sheet_name)


styled = df.style.applymap(highlight_nonempty)

html_table = df.to_html(index=False, border=0.5, justify='center',  na_rep='')

# 3. Email settings (update these)
sender_email = "prithvi@nandus.com"
receiver_email
# receiver_email = ['prithvi@nandus.com','vijaym@nandus.com','Naveen.Johnson@nandus.com']
# cc_email = ['madhukumar.cm@nandus.com']
email_password = "fheZnX0UQ"  # For Gmail/Outlook, use an App Password if 2FA is enabled
yesterday = (date.today() - timedelta(days=1)).strftime("%Y-%m-%d")
subject = f"Retail Stores Network Uptime/Downtime Summary – {yesterday}"

custom_css = """
<style>
table, th, td {
    border: 1px solid black;
    border-collapse: collapse;
    padding: 8px;
}
th {background-color: #f2f2f2;}
</style>
"""

body = f"""
<html>
 <head>{custom_css}</head>
  <body>
    {html_table}
  </body>
</html>
"""
to_header = ", ".join(receiver_email)
cc_header = ", ".join(cc_email)

# 4. Build the email & attach Excel file
msg = MIMEMultipart()
msg["From"] = sender_email
msg["To"] = to_header
msg["Cc"] = cc_header
msg["Subject"] = subject
msg.attach(MIMEText(body, "html"))

with open(excel_path, "rb") as f:
    part = MIMEApplication(f.read(), Name=os.path.basename(excel_path))
part["Content-Disposition"] = f'attachment; filename="{os.path.basename(excel_path)}"'
msg.attach(part)

# 5. Send the email (example for Outlook/Office365 SMTP; for Gmail, use 'smtp.gmail.com' and correct port)
smtp_server = "smtp.office365.com"  # Or "smtp.gmail.com"
port = 587

try:
    with smtplib.SMTP(smtp_server, port) as server:
        server.starttls()
        server.login(sender_email, email_password)
        server.send_message(msg)
    print("✅ Email sent successfully!")
except Exception as e:
    print(f"❌ Error sending email: {e}")
