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
            'Reference Paper Link': 'https://dl.acm.org/doi/abs/10.1145/3542945',
            'Paper/Case Study': 'Survey / Systematic Review',
            'Topic': 'Testing, Validation, and Verification of Robotic and Autonomous Systems',
            'Kind of Robot-> which specific robot': 'RAS (Robotic and Autonomous Systems in general)',
            'Problem Statement/Purpose': 'Perform a systematic literature review to identify strengths and gaps in testing techniques, models, tools, and applicability for RAS',
            'Solution- whether they have platform, proof, tool': 'Reviewed 195 studies using SERP-TEST taxonomy, categorized models, tools, and metrics used in the domain',
            'Simulation/Real Time/ virtual/ remote': 'Various (Survey covers Model testing, Simulation, Formal verification, etc.)',
            'Algorithm': 'N/A (Systematic Literature Review)',
            'Achievement': 'Mapped out the landscape of RAS testing, revealing high usage of temporal logics and state-machines, but a lack of industrial applicability and standardized benchmarks',
            'Accuracy measure': 'Reviewed uses of failure count, state-space size, and verification time as common metrics',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Identified a gap considering consolidated benchmarks for various types of autonomous systems'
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
        
        print("Successfully appended the new survey row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
