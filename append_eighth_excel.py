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
            'Reference Paper Link': 'https://arxiv.org/abs/2602.02293',
            'Paper/Case Study': 'Mapping Study / Literature Review',
            'Topic': 'Software Testing in Robotics (Connecting robotics testing with software testing theory)',
            'Kind of Robot-> which specific robot': 'General robotics (uses service robot PAL Robotics TIAGo as a running example)',
            'Problem Statement/Purpose': 'Robot software is intrinsically hard to test due to hardware interaction, uncertainty, and autonomy. Robotics testing is fragmented and lacks adoption of comprehensive software testing standards.',
            'Solution- whether they have platform, proof, tool': 'Conducted a mapping study of 247 robotics testing papers, mapping them to software testing standards (e.g., ISO 29119) to identify gaps, trends, and challenges.',
            'Simulation/Real Time/ virtual/ remote': 'Reviews literature covering both Simulation-Based and Real-World Testing',
            'Algorithm': 'N/A (Literature review/Mapping study)',
            'Achievement': 'Identified that robot testing focuses mostly on system-level/end-to-end testing with black-box techniques, lacking unit/integration tests and standardized procedures. Highlighted the simulation-reality gap as a persistent challenge.',
            'Accuracy measure': 'N/A (Review paper)',
            'support quality assurance': 'Yes (Paper is entirely focused on testing and QA)',
            'Any testing benchmarks': 'Mentions RoboCup@Home as an inspiration for the running example, but reviews 247 papers broadly'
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
        
        print("Successfully appended the eighth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
