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
            'Reference Paper Link': 'https://www.frontiersin.org/journals/robotics-and-ai/articles/10.3389/frobt.2024.1363281/full',
            'Paper/Case Study': 'Journal Article (Frontiers in Robotics and AI)',
            'Topic': 'Composable and executable scenarios for simulation-based testing of mobile robots',
            'Kind of Robot-> which specific robot': 'Mobile Robots (KELO Robile platform)',
            'Problem Statement/Purpose': 'Simulation-based testing is challenging due to the difficulty of specifying and executing complex, variable testing scenarios (scenery models and tasks).',
            'Solution- whether they have platform, proof, tool': 'Proposed composable and executable scenarios using FloorPlan DSL, JSON-LD, Gazebo plugins, and a Scenario Composer tool.',
            'Simulation/Real Time/ virtual/ remote': 'Simulation (Gazebo, ROS navigation stack)',
            'Algorithm': 'Model-based scenario generation, DSL-based environment parsing',
            'Achievement': 'Facilitated reuse of models, allowed systematic construction of richer scenarios, and uncovered dormant bugs in the ROS navigation stack.',
            'Accuracy measure': 'Identified bugs in configuration, Localization error metric, Navigation success',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Tested indoor navigation stack (ROS move_base, Navfn, DWA, AMCL)'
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
        
        print("Successfully appended the fourth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
