import pymysql
import pandas as pd
from sqlalchemy import create_engine
from datetime import datetime

# ---------- AWS RDS Connection Details ----------
DB_HOST = "nandusfeed-prod-rds8-replica2.cmrjrnkixiqn.ap-south-1.rds.amazonaws.com"   # e.g. mydb.abcdefg123.us-east-1.rds.amazonaws.com
DB_PORT = 3323
DB_USER = "prithvi"
DB_PASSWORD = "ml3oy5bc4@#2auh"
DB_NAME = "test"

# ---------- SQL Query ----------
QUERY = """
SELECT * FROM tbl_sales_order_b
LIMIT 10;
"""

# ---------- Local Excel Output ----------
today = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
excel_file = f"aws_rds_data_{today}.xlsx"

try:
    print("Connecting to AWS RDS MySQL...")
    # Create SQLAlchemy engine for connection
    engine = create_engine(f"mysql+pymysql://{DB_USER}:{DB_PASSWORD}@{DB_HOST}:{DB_PORT}/{DB_NAME}")

    # Read data into a pandas DataFrame
    df = pd.read_sql(QUERY, engine)

    if not df.empty:
        # Save DataFrame to Excel
        df.to_excel(excel_file, index=False)
        print(f"✅ Data fetched and saved successfully: {excel_file}")
    else:
        print("⚠️ Query returned no data.")

except Exception as e:
    print(f"❌ Error: {e}")

finally:
    if 'engine' in locals():
        engine.dispose()
