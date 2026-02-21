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
            'Reference Paper Link': 'https://link.springer.com/chapter/10.1007/978-3-031-46452-2_22',
            'Paper/Case Study': 'Book Chapter (Artificial Intelligence in Manufacturing)',
            'Topic': 'Human in the AI Loop via xAI and Active Learning for Visual Inspection',
            'Kind of Robot-> which specific robot': 'Collaborative robots (cobots), automated optical inspection systems',
            'Problem Statement/Purpose': 'Redesign the role of humans in visual inspection from repetitive tasks to cognitive roles by making AI models more interpretable and robust.',
            'Solution- whether they have platform, proof, tool': 'Implemented an AI-first human-centric visual inspection approach using Active Learning, Explainable AI (XAI), and Human-Digital Twins (HDT).',
            'Simulation/Real Time/ virtual/ remote': 'Real-time plant data and Human-Digital Twins',
            'Algorithm': 'Active Learning, XAI (anomaly maps), CNNs, Adversarial Training',
            'Achievement': 'Showed active learning reduces labeling work; used HDTs to monitor worker fatigue; identified adversarial training as the best defense against attacks on visual models.',
            'Accuracy measure': 'Classification accuracy for visual inspection (baseline 93-98%) and robustness against adversarial attacks (DeepFool, FGSM, PGD, NewtonFool).',
            'support quality assurance': 'Yes',
            'Any testing benchmarks': 'Manufacturing datasets from Philips Consumer Lifestyle BV and Iber-Oleff'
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
        
        print("Successfully appended the seventh paper row.")
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)

if __name__ == "__main__":
    main()
