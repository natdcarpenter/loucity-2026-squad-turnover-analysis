import pandas as pd
from pathlib import Path
from openpyxl import load_workbook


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

            worksheet.column_dimensions[column_letter].width = min(max_length + 2, max_width)

    workbook.save(file_path)

# Project folder
project_folder = Path(
    "/Users/nathan/Documents/personal_projects/loucity_2026_roster_analysis"
)

processed_folder = project_folder/"data:/processed:"


# Cleaned Excel files
standard_file = processed_folder / "cleaned_standard_stats_2023_2026.xlsx"
misc_file = processed_folder / "cleaned_misc_stats_2023_2026.xlsx"

# Seasons in the project
seasons = ["2023", "2024", "2025", "2026"]

# Columns used to match the player records
matching_columns = ["Player", "Squad", "Season"]

# Store the combined seasons
all_seasons = []

for season in seasons:

    print(f"Processing {season}...")

    # Read Standard Stats
    standard = pd.read_excel(standard_file, sheet_name=season)

    # Read Miscellaneous Stats
    misc = pd.read_excel(misc_file, sheet_name=season)
    
    # Converts "Seasons" to integers
    standard["Season"] = int(season)
    misc["Season"] = int(season)

    # Clean player and squad names
    for df in [standard, misc]:
        df["Player"] = df["Player"].astype("string").str.strip()
        df["Squad"] = df["Squad"].astype("string").str.strip()

    # Find the Miscellaneous Stats columns
    # that are not already in Standard Stats
    misc_columns = [
        column for column in misc.columns
        if column not in standard.columns
    ]

    # Keep the matching columns and the unique Misc Stats
    misc = misc[matching_columns + misc_columns]

    # Combine the two datasets
    combined = standard.merge(misc, on=matching_columns, how="left", validate="one_to_one")

    # Store the combined season
    all_seasons.append(combined)

    print(f"{season} completed.")

# Combine all seasons into one master dataset
master_stats = pd.concat(all_seasons,ignore_index=True)

# Sort players by name and season
master_stats = master_stats.sort_values(by=["Player", "Season", "Squad"])

# Moves "Season" to the left
season_column = master_stats.pop("Season")
master_stats.insert(4, "Season", season_column)
    
# Save the master dataset
output_file = processed_folder / "master_player_stats_2023_2026.xlsx"

master_stats.to_excel(output_file, sheet_name="master_stats", index=False)

autofit_excel(output_file)

print("All seasons have been combined.")
print(f"Master file saved to: {output_file}")