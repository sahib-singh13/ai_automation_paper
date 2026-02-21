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
        
        # New row data with CORRECT columns
        new_row = {
            'Reference Paper Link': 'https://onlinelibrary.wiley.com/doi/abs/10.1002/smr.2259',
            'Paper/Case Study': 'Journal Article',
            'Topic': 'Automated testing in robotic process automation projects',
            'Kind of Robot-> which specific robot': 'RPA (Robotic Process Automation) software robots',
            'Problem Statement/Purpose': 'Testing RPA robots in production entails high risk as testing environments are not always available (e.g. in Business Process Outsourcing).',
            'Solution- whether they have platform, proof, tool': 'Automated generation of a testing environment (fake application) and test suite using UI logs from human workers.',
            'Simulation/Real Time/ virtual/ remote': 'Simulated test environment (fake application UI)',
            'Algorithm': 'Automatic testing process algorithm comparing robot UI events against UI log events',
            'Achievement': 'Successfully evaluated their testing platform which validates RPA robot behavior safely before deploying to production.',
            'Accuracy measure': 'Pass rates (%True+, %True-) based on matching clicks and keystrokes',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Moodle web platform user interaction test cases'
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
        
        print("Successfully appended the fifth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
