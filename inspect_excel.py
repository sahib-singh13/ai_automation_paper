import pandas as pd
import sys

def main():
    file_path = "Research Data _ AI Testing in Robots (1).xlsx"
    try:
        df = pd.read_excel(file_path, sheet_name=None)
        for sheet_name, sheet_data in df.items():
            print(f"--- Sheet: {sheet_name} ---")
            print("Columns:", sheet_data.columns.tolist())
            print("First 3 rows:")
            print(sheet_data.head(3).to_markdown())
            print("\n")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
