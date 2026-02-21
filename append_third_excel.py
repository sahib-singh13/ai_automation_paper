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
            'Reference Paper Link': 'https://link.springer.com/chapter/10.1007/978-3-031-55817-7_3',
            'Paper/Case Study': 'Paper/Chapter in Book',
            'Topic': 'Trust in Robot Benchmarking and Benchmarking for Trustworthy Robots',
            'Kind of Robot-> which specific robot': 'RAS (Robots in general, mentions domestic, agricultural, delivery, etc.)',
            'Problem Statement/Purpose': 'Trustworthy evaluation of robots outside lab conditions, incorporating both functional and non-functional qualities like trust and fault tolerance.',
            'Solution- whether they have platform, proof, tool': 'Proposed a progressive and iterative benchmarking process (dataset-based, remote robot, and field evaluations).',
            'Simulation/Real Time/ virtual/ remote': 'Dataset, Remote, and Field testing (Physical test-beds)',
            'Algorithm': 'N/A (Benchmarking Methodology)',
            'Achievement': 'Developed an evaluation framework that includes out-of-distribution data, failure scenarios, and user studies to improve trustworthiness.',
            'Accuracy measure': 'Functional and Task Benchmarks (FBMs and TBMs), Social acceptance score',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'HEART-MET competition, METRICS project'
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
        
        print("Successfully appended the third paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
