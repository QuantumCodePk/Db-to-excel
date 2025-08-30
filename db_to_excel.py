import cx_Oracle
import pandas as pd

def oracle_to_excel(username, password, dsn, query, output_path):
    """
    Fetches data from an Oracle database and saves it to an Excel file.

    Args:
        username (str): The username for the Oracle database.
        password (str): The password for the Oracle database.
        dsn (str): The Data Source Name for the Oracle database.
        query (str): The SQL query to execute.
        output_path (str): The path to the output Excel file.
    """
    try:
        # Connect to the Oracle database
        connection = cx_Oracle.connect(username, password, dsn)
        print("Successfully connected to Oracle database")

        # Fetch data using pandas
        df = pd.read_sql(query, connection)
        print("Data fetched successfully")

        # Save data to Excel
        df.to_excel(output_path, index=False)
        print(f"Data successfully saved to {output_path}")

    except cx_Oracle.Error as error:
        print(f"Error connecting to Oracle or fetching data: {error}")
    finally:
        # Close the connection
        if 'connection' in locals() and connection:
            connection.close()
            print("Database connection closed")

if __name__ == "__main__":
    # --- PLEASE REPLACE WITH YOUR DETAILS ---
    DB_USERNAME = "your_username"
    DB_PASSWORD = "your_password"
    # Example DSN: "your_hostname:your_port/your_service_name"
    DB_DSN = "your_dsn"
    SQL_QUERY = "SELECT * FROM your_table"
    OUTPUT_FILE = "output.xlsx"
    # -----------------------------------------

    oracle_to_excel(DB_USERNAME, DB_PASSWORD, DB_DSN, SQL_QUERY, OUTPUT_FILE)
