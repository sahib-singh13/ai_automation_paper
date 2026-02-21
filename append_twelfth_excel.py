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
            'Reference Paper Link': 'https://scholar.archive.org/work/44s6wehq4rchbojyixl7i74jou/access/wayback/https://digikogu.taltech.ee/et/Download/abedd93b-3ee8-4f3c-bd86-1e637acbd2cf/ModelBasedTestingFrameworkforAutonomousMulti.pdf',
            'Paper/Case Study': 'Model-Based Testing Framework for Autonomous Multi-Robot Systems',
            'Topic': 'Model-Based Testing for Autonomous Multi-Robot Systems (Long-Term Autonomy, Quality Assurance)',
            'Kind of Robot-> which specific robot': 'Autonomous multi-robot systems (e.g., robotic security systems, patrolling robots in smart buildings)',
            'Problem Statement/Purpose': 'Ensuring functional correctness, performance, reliability, and safety of autonomous multi-robot systems in dynamic environments without expensive and time-consuming full-scale field tests.',
            'Solution- whether they have platform, proof, tool': 'Proposed TestIt toolkit: an open, scalable multi-pipeline architecture for automated model-based testing with adaptive test optimization techniques.',
            'Simulation/Real Time/ virtual/ remote': 'Simulation-based integration testing (using ROS) and field validation.',
            'Algorithm': 'Adaptive test optimization algorithm utilizing a multi-pipeline architecture for test thread communication and model-based test generation.',
            'Achievement': 'Improved testing process performance, demonstrated efficient test optimization in a robotic security system case study, and minimized validation time and cost during early design stages.',
            'Accuracy measure': 'Test coverage measurement, test performance tracking, and provable test correctness.',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Smart building robotic security system case study (patrolling robots navigation and intruder detection).'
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
        
        print("Successfully appended the twelfth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
