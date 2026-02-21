import pandas as pd
import sys

def main():
    file_path = "Research Data _ AI Testing in Robots (1).xlsx"
    sheet_name = 0 # Default sheet (first sheet)
    
    try:
        # Load the whole workbook and the target sheet
        all_sheets = pd.read_excel(file_path, sheet_name=None)
        target_sheet_name = list(all_sheets.keys())[0]
        df_target = all_sheets[target_sheet_name]
        
        # The last row we added has NaN for the original columns, and data in the wrong columns
        # We need to drop the last row
        df_target = df_target.iloc[:-1]
        
        # We also need to drop the newly created columns
        bad_cols = ['URL', 'Paper/Article', 'Title', 'Year', 'Objective', 'Domain / Field', 'Testing Phase', 'Method', 'Pros', 'Cons', 'Framework', 'Metrics']
        df_target = df_target.drop(columns=[c for c in bad_cols if c in df_target.columns])
        
        # New row data with CORRECT columns
        new_row = {
            'Reference Paper Link': 'https://theses.hal.science/tel-05321976v2',
            'Paper/Case Study': 'PhD Thesis',
            'Topic': 'Virtual worlds generation for testing autonomous robots in simulation',
            'Kind of Robot-> which specific robot': 'AS (Autonomous Systems), Oz (agricultural robot)',
            'Problem Statement/Purpose': 'Testing autonomous robots in simulation with structured data and constraints',
            'Solution- whether they have platform, proof, tool': 'TAF (Test Automation Framework), Pairwise Testing algorithm for structured data',
            'Simulation/Real Time/ virtual/ remote': 'Simulation (Software-in-the-loop / SIL)',
            'Algorithm': 'Combinatorial/Pairwise testing',
            'Achievement': 'Minimizes test suite size while retaining high choice/pair coverage',
            'Accuracy measure': 'Test suite size, Coverage metrics, Generation time',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Tax management system, Oz robot perception'
        }
        
        new_df = pd.DataFrame([new_row])
        df_target = pd.concat([df_target, new_df], ignore_index=True)
        
        # Write back all sheets
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='w') as writer:
            for s_name, s_df in all_sheets.items():
                if s_name == target_sheet_name:
                    df_target.to_excel(writer, sheet_name=s_name, index=False)
                else:
                    s_df.to_excel(writer, sheet_name=s_name, index=False)
        
        print("Successfully fixed the row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
