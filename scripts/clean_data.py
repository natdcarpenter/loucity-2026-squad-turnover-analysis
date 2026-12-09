import pandas as pd
from openpyxl import load_workbook

project_folder = "/Users/nathan/Documents/personal_projects/loucity_2026_roster_analysis"

raw_folder = project_folder + "/data:/raw:"
processed_folder = project_folder + "/data:/processed:"

standard_file = raw_folder + "/USLC Seasonal Standard Stats.xlsx"
misc_file = raw_folder + "/USLC Seasonal Miscellaneous Stats .xlsx"
rankings_file = raw_folder + "/USLC Seasonal Rankings.xlsx"

seasons = ["2023", "2024", "2025", "2026"]

"""
Cleaning function
"""
def clean_dataframe(df):
    """Clean column names and remove repeated header rows."""

    # Remove leading/trailing spaces from column names
    df.columns = df.columns.astype(str).str.strip()

    # Remove repeated header rows
    if "Player" in df.columns:
        df = df[df["Player"] != "Player"]

    # Remove completely empty rows
    df = df.dropna(how="all")

    # Reset row numbering
    df = df.reset_index(drop=True)

    return df

"""
Cleaning function for standard_file
"""
def clean_standard_stats(df):
    """Apply the user's Standard Stats cleaning rules."""

    df = clean_dataframe(df)

    # Remove unnecessary columns
    df = df.drop(columns=["Rk", "Nation", "Born"])
    df = df.drop(columns=df.columns[16:23])

    return df

"""
Cleaning function for misc_file
"""
def clean_misc_stats(df):
    """Apply the user's Miscellaneous Stats cleaning rules."""

    df = clean_dataframe(df)
    
    # Set PKwon & PKcon values to null
    null_columns = ["PKwon", "PKcon"]
    for col in null_columns:
        if col in df.columns:
            df[col] = pd.NA

            
    # Remove unnecessary columns
    df = df.drop(columns=["Rk", "Nation", "Born"])

    return df

"""
Cleaning function for rankings_file
"""
def clean_rankings(df):
    """Apply the user's Rankings cleaning rules."""

    df = clean_dataframe(df)

    # Remove unnecessary columns
    df = df.drop(columns=["Attendance", "Top Team Scorer", "Goalkeeper", "Notes"])

    return df

"""
Excel autofit function
"""
def autofit_excel(file_path, max_width=45):
    """Automatically adjust column widths in every worksheet."""

    workbook = load_workbook(file_path)

    for worksheet in workbook.worksheets:

        for column_cells in worksheet.iter_cols():

            column_letter = column_cells[0].column_letter

            max_length = 0

            for cell in column_cells:
                if cell.value is not None:
                    cell_length = len(str(cell.value))
                    max_length = max(max_length, cell_length)

            worksheet.column_dimensions[column_letter].width = min(
                max_length + 2,
                max_width
            )

    workbook.save(file_path)

"""
Process standards_stats.xlsx
"""
standard_output = (processed_folder + "/cleaned_standard_stats_2023_2026.xlsx")

with pd.ExcelWriter(standard_output, engine="openpyxl") as writer:

    for season in seasons:

        sheet_name = f"std_{season}"

        df = pd.read_excel(standard_file, sheet_name=sheet_name, header=1)

        df = clean_standard_stats(df)

        df.to_excel(writer, sheet_name=season, index=False)

        print(f"Standard Stats {season} processed.")
autofit_excel(standard_output)

"""
Process misc_stats.xlsx
"""
misc_output = (processed_folder + "/cleaned_misc_stats_2023_2026.xlsx")

with pd.ExcelWriter(misc_output, engine="openpyxl") as writer:

    for season in seasons:

        sheet_name = f"misc_{season}"

        df = pd.read_excel(misc_file, sheet_name=sheet_name, header=1)

        df = clean_misc_stats(df)

        df.to_excel(writer, sheet_name=season, index=False)

        print(f"Misc Stats {season} processed.")
autofit_excel(misc_output)

"""
Process rankings.xlsx
"""
rankings_output = (processed_folder + "/cleaned_rankings_2023_2026.xlsx")
rankings_workbook = pd.ExcelFile(rankings_file)

with pd.ExcelWriter(rankings_output, engine="openpyxl") as writer:

    for sheet_name in rankings_workbook.sheet_names:

        rankings = pd.read_excel(rankings_file, sheet_name=sheet_name)

        rankings = clean_rankings(rankings)

        rankings.to_excel(writer, sheet_name=sheet_name, index=False)

        print(f"Rankings sheet '{sheet_name}' processed.")

autofit_excel(rankings_output)

output_path = "/Users/nathan/Documents/personal_projects/loucity_2026_roster_analysis/data:/processed:/clean_std_stats.xlsx"

std_stats = pd.read_excel(standard_file, sheet_name = "std_2026", header = 1)
misc_stats = pd.read_excel(misc_file, sheet_name = "misc_2026", header = 1)
season_rankings = pd.read_excel(rankings_file, sheet_name = "uslc_east_2026", header = 1)

std_stats.columns = std_stats.columns.astype(str).str.strip()

std_stats = std_stats[std_stats["Player"] != "Player"]

std_stats = std_stats.drop(columns=["Rk", "Nation", "Born"])
std_stats = std_stats.drop(columns=std_stats.columns[16:23])

std_stats = std_stats.reset_index(drop=True)
std_stats.to_excel(output_path, index=False)

print(f"Cleaned file saved to: {output_path}")
