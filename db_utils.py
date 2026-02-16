"""
db_utils.py
Reusable PostgreSQL connection and query utilities.
"""

import os
import psycopg2
import pandas as pd
import warnings

warnings.filterwarnings('ignore')

# List of dangerous SQL keywords that modify data
DANGEROUS_KEYWORDS = ['INSERT', 'UPDATE', 'DELETE', 'DROP', 'ALTER', 'CREATE', 'TRUNCATE', 'GRANT', 'REVOKE']

def load_env(dotenv_path=None):
    """
    Load environment variables from a .env file if present.
    """
    if dotenv_path is None:
        dotenv_path = os.path.join(os.getcwd(), ".env")
    try:
        from dotenv import load_dotenv
    except ImportError:
        import sys, subprocess
        subprocess.check_call([sys.executable, "-m", "pip", "install", "python-dotenv"])
        from dotenv import load_dotenv
    if os.path.exists(dotenv_path):
        load_dotenv(dotenv_path)
        print("✓ Loaded environment from .env")
    else:
        print("⚠️ .env file not found; using system environment")

def get_db_config(db_name):
    """
    Get database configuration from environment variables using a DB name prefix.
    """
    prefix = db_name.strip().upper().replace("-", "_")
    def required(key):
        val = os.getenv(f"{prefix}_{key}")
        if not val:
            raise RuntimeError(f"Missing env var: {prefix}_{key}")
        return val
    return {
        "host": required("HOST"),
        "user": required("USER"),
        "password": required("PASSWORD"),
        "database": required("DATABASE"),
        "port": int(os.getenv(f"{prefix}_PORT", "5432")),
        "schema": os.getenv(f"{prefix}_SCHEMA", "public"),
    }

def connect_postgres(db_name):
    """
    Load environment, resolve credentials, and connect to PostgreSQL. Returns (conn, cursor).
    """
    load_env()
    try:
        config = get_db_config(db_name)
        conn = psycopg2.connect(
            host=config["host"],
            user=config["user"],
            password=config["password"],
            database=config["database"],
            port=config["port"],
        )
        cursor = conn.cursor()
        print("✓ PostgreSQL database connection established successfully!")
        # Test query to verify connection
        cursor.execute("SELECT version();")
        db_version = cursor.fetchone()
        print(f"Connected to: {db_version[0]} (DB '{db_name}')")
        return conn, cursor
    except RuntimeError as cfg_err:
        prefix = db_name.strip().upper().replace("-", "_")
        print(f"✗ Configuration error: {cfg_err}")
        print(f"Expected environment variables in .env with prefix '{prefix}_': HOST, USER, PASSWORD, [PORT], [SCHEMA]")
        return None, None
    except (Exception, psycopg2.Error) as error:
        print(f"✗ Connection failed: {error}")
        return None, None

def is_safe_query(query):
    """
    Check if the query is safe (read-only) and doesn't modify the database.
    Returns: (is_safe: bool, message: str)
    """
    import re
    query_upper = query.strip().upper()
    for keyword in DANGEROUS_KEYWORDS:
        pattern = r'\b' + keyword + r'\b'
        if re.search(pattern, query_upper):
            return False, f"❌ BLOCKED: Query contains '{keyword}' - Data modification queries are not allowed!"
    return True, "✓ Query passed safety check"

def run_query(query, conn):
    """
    Execute a SELECT query safely and return results as a pandas DataFrame.
    Parameters:
    - query (str): SQL SELECT query to execute
    - conn: psycopg2 connection object
    Returns:
    - pd.DataFrame: Query results as a DataFrame, or None if query fails
    """
    try:
        is_safe, message = is_safe_query(query)
        if not is_safe:
            print(message)
            print("⚠️  WARNING: This operation is not allowed. Only READ queries (SELECT) are permitted.")
            return None
        print(message)
        if conn is None:
            print("❌ No active DB connection. Provide a valid connection object.")
            return None
        df = pd.read_sql(query, conn)
        print(f"✓ Query executed successfully! Retrieved {len(df)} rows.")
        return df
    except Exception as e:
        print(f"❌ Query error: {str(e)}")
        return None

# Example usage:
# conn, cursor = connect_postgres("base_data_db")
# df = run_query("SELECT * FROM my_table;", conn)
# conn.close()
