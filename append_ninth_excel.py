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
            'Reference Paper Link': 'https://sidhardhburre.com/CS3250/final.pdf',
            'Paper/Case Study': 'Survey / Analysis Paper',
            'Topic': 'An Analysis of the Difficulties of Testing Robot Systems for Real World Use',
            'Kind of Robot-> which specific robot': 'General robotics (mentions autonomous vehicles, multi-robot teams like Cooperative Robotic Watercraft, soccer robots)',
            'Problem Statement/Purpose': 'Analyze the difficulties in testing robots, specifically focusing on the simulation-reality gap and the challenges of relying solely on either simulation or real-world testing.',
            'Solution- whether they have platform, proof, tool': 'Discusses existing methods (simulation, record-and-replay, real-world testing) and highlights Generative Neural Networks as a potential solution to bridge the simulation-reality gap.',
            'Simulation/Real Time/ virtual/ remote': 'Both (Discusses Simulation and Real-world field testing)',
            'Algorithm': 'Generative Neural Networks (mentioned as a potential solution from literature)',
            'Achievement': 'Concluded that a blend of real-world and simulation testing is most effective. Record and replay is useful, but relying on simulated data alone is insufficient.',
            'Accuracy measure': 'N/A (Analysis paper)',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'N/A'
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
        
        print("Successfully appended the ninth paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
