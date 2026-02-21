import pandas as pd
import sys

def main():
    file_path = "Research Data _ AI Testing in Robots (1).xlsx"
    sheet_name = 0 # Default sheet (first sheet)
    
    try:
        # Load the whole workbook and the target sheet
        writer = pd.ExcelWriter(file_path, engine='openpyxl', mode='a', if_sheet_exists='overlay')
        workbook = writer.book
        
        # Read the existing data to find how many rows are there
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        
        # New row data
        new_row = {
            'URL': 'https://theses.hal.science/tel-05321976v2',
            'Paper/Article': 'Thesis',
            'Title': 'Virtual worlds generation for testing autonomous robots in simulation',
            'Year': 2025,
            'Objective': 'Virtual worlds generation for testing autonomous robots in simulation',
            'Domain / Field': 'Autonomous systems, Robotics',
            'Testing Phase': 'Software-in-the-loop (SIL)',
            'Method': 'Combinatorial testing, Pairwise testing, TAF tool for input generation',
            'Pros': 'Generates diverse data structures with semantic constraints, minimizes test suite size',
            'Cons': 'Simulation limits accuracy, relies heavily on data models design manually',
            'Framework': 'TAF (Test Automation Framework)',
            'Metrics': 'Coverage (pairs/choices) and test suite generation time'
        }
        
        # Create a dataframe with the new row
        new_df = pd.DataFrame([new_row])
        
        # Find the max row to append to
        start_row = len(df) + 1 # +1 for header
        
        # Append the new dataframe
        sheet_target = list(pd.read_excel(file_path, sheet_name=None).keys())[0]
        
        # We can also just use pandas concat and save it entirely
        # It's safer to read, concat, and write
        all_sheets = pd.read_excel(file_path, sheet_name=None)
        
        # Append to the first sheet
        target_sheet_name = list(all_sheets.keys())[0]
        df_target = all_sheets[target_sheet_name]
        
        new_df = pd.DataFrame([new_row])
        df_target = pd.concat([df_target, new_df], ignore_index=True)
        
        # Write back all sheets
        with pd.ExcelWriter(file_path, engine='openpyxl', mode='w') as writer2:
            for s_name, s_df in all_sheets.items():
                if s_name == target_sheet_name:
                    df_target.to_excel(writer2, sheet_name=s_name, index=False)
                else:
                    s_df.to_excel(writer2, sheet_name=s_name, index=False)
        
        print("Successfully appended the row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
