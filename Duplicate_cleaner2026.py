import pandas as pd
from pathlib import Path

def remove_duplicates():
    # Define paths
    input_folder = Path("input")
    output_folder = Path("output")

    input_file = input_folder / ""
    output_file = output_folder / "clean_output.xlsx"

    # Create output folder if it doesn't exist
    output_folder.mkdir(parents=True, exist_ok=True)

    # Read Excel
    df = pd.read_excel(input_file)

    # Remove duplicates (keep first occurrence)
    df_unique = df.drop_duplicates(keep="first")

    # Save cleaned file
    df_unique.to_excel(output_file, index=False)

    print(f"Done. File saved at: {output_file}")

if __name__ == "__main__":
    remove_duplicates()