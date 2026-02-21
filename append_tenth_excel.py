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
            'Reference Paper Link': 'https://www.mdpi.com/2075-1702/13/6/504',
            'Paper/Case Study': 'A Unified Framework for Automated Testing of Robotic Process Automation Workflows Using Symbolic and Concolic Analysis',
            'Topic': 'Automated testing of Robotic Process Automation (RPA) workflows',
            'Kind of Robot-> which specific robot': 'Software robots / RPA bots (specifically UiPath workflows)',
            'Problem Statement/Purpose': 'Testing RPA implementations remains challenging due to the dynamic nature of workflows. Current methods rely on manual or fragile black-box techniques lacking internal control-flow analysis.',
            'Solution- whether they have platform, proof, tool': 'Proposed an open-source testing framework that integrates symbolic execution and concolic testing strategies (white-box testing) with customized annotations and mocking support to enhance workflow validation.',
            'Simulation/Real Time/ virtual/ remote': 'Simulation / White-box testing framework',
            'Algorithm': 'Symbolic execution, concolic execution, and a custom "All States Once" greedy coverage strategy using SMT solvers like Z3.',
            'Achievement': 'Demonstrated that their automated testing approaches significantly improve test coverage, reduce manual effort, and enhance reliability across multiple industrial RPA use cases (e.g., banking, healthcare).',
            'Accuracy measure': 'Coverage rate (achieved 100% coverage time metrics for evaluated applications)',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Evaluated on real-world models: BankLoan, Automating Loan Operations, Employee Management, Hospital Services, Producer-Consumer Communication Pattern, etc.'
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
        
        print("Successfully appended the tenth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
