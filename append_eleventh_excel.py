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
            'Reference Paper Link': 'https://arxiv.org/abs/2405.20013',
            'Paper/Case Study': 'Repeatable and Reliable Efforts of Accelerated Risk Assessment in Robot Testing',
            'Topic': 'Risk Assessment in Robot Testing (Repeatability and Reliability of Accelerated Risk Assessment)',
            'Kind of Robot-> which specific robot': 'General robots / Legged robots (Evaluated on inverted pendulum and 7-DoF planar bipedal robot Rabbit)',
            'Problem Statement/Purpose': 'Testing algorithms for risk estimation using importance sampling lack repeatability and reliability, often giving different estimates over multiple trials and requiring vastly different efforts for different subjects.',
            'Solution- whether they have platform, proof, tool': 'Proposed Algorithm 3, an accelerated risk assessment algorithm using importance sampling that provably integrates repeatability and reliability through statistical query interval mapping.',
            'Simulation/Real Time/ virtual/ remote': 'Simulation-based testing',
            'Algorithm': 'Algorithm 3 (Importance-sampling based repeatable and reliable testing algorithm, compared against traditional RHW-based testing) testing controllers like LQR, NMPC, PID, RL, ALIP.',
            'Achievement': 'Achieved 100% repeatability, precision, and efficiency across multiple testing attempts on an inverted pendulum and a bipedal robot Rabbit under push-over tasks, outperforming usual Relative Half-Width (RHW) termination criteria.',
            'Accuracy measure': 'Estimation error bound in l-1 norm and probabilities (e.g., probability of repeatability β and reliability bounds)',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Inverted pendulum push-over task and 7-DoF planar bipedal robot Rabbit push-over task.'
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
        
        print("Successfully appended the eleventh paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
