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
            'Reference Paper Link': 'https://chiabhoward.github.io/assets/pdf/ase25.pdf',
            'Paper/Case Study': 'Conference/Conceptual Paper (ASE 2024/2025 likely based on title)',
            'Topic': 'Human-In-The-Loop Oracle Learning for Simulation-Based Testing',
            'Kind of Robot-> which specific robot': 'Drones (Specifically Drone-based last-mile delivery)',
            'Problem Statement/Purpose': 'Supervised learning for oracle learning requires expensive manual labeling, while unsupervised learning sacrifices accuracy. A new approach is needed to refine oracles with reduced human effort.',
            'Solution- whether they have platform, proof, tool': 'Proposed a conceptual framework for human-in-the-loop oracle learning (active learning) for robotic simulation-based testing.',
            'Simulation/Real Time/ virtual/ remote': 'Simulation-based testing',
            'Algorithm': 'Active learning (semi-supervised), clustering, temporal logic formulas (STL)',
            'Achievement': 'Outlined a conceptual framework to leverage human feedback to iteratively refine oracles without fully manual labeling, addressing key research challenges.',
            'Accuracy measure': 'Proposed evaluation metrics: oracle accuracy, sample efficiency, inference efficiency. (Conceptual phase)',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'N/A (Conceptual paper)'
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
        
        print("Successfully appended the sixth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
