import os
import sys
import openpyxl
from pathlib import Path
from typing import List, Any
import genanki


def xlsx_folder_to_list(folder_path: str) -> List[List[str]]:
    """
    Converts all xlsx files in a folder to a list.
    Each row is prefixed with the sheet name.
    """
    result_list = []
    folder = Path(folder_path)
    
    if not folder.exists():
        raise ValueError(f"Folder does not exist: {folder_path}")
    
    if not folder.is_dir():
        raise ValueError(f"Path is not a directory: {folder_path}")
    
    # Find all xlsx files in the folder
    xlsx_files = sorted(folder.glob("*.xlsx"))
    
    if not xlsx_files:
        print(f"No xlsx files found in {folder_path}")
        return result_list
    
    # Process each xlsx file
    for xlsx_file in xlsx_files:
        filename = xlsx_file.name
        print(f"Processing file: {filename}")
        
        try:
            # Open the workbook
            workbook = openpyxl.load_workbook(xlsx_file, data_only=True)
            
            # Process each sheet in the workbook
            for sheet_name in workbook.sheetnames:
                sheet = workbook[sheet_name]
                print(f"  Processing sheet: {sheet_name}")
                
                # Iterate through all rows in the sheet
                for row_idx, row in enumerate(sheet.iter_rows(values_only=True), start=1):
                    # Create a new list entry: [sheet_name, ...row_values...]
                    row_data = [sheet_name] + list(row)
                    result_list.append(row_data)
            
            workbook.close()
            
        except Exception as e:
            print(f"Error processing file {filename}: {str(e)}")
            continue
    
    return result_list

def list_to_apkg(cards: List[List[str]]) -> None:
    my_model = genanki.Model(
        1,
        "Flashcards Model",
        fields=[
            {"name": "Sheet"},
            {"name": "C1"},
            {"name": "C2"},
        ],
        templates=[
            {
                "name": "Card 1",
                "qfmt": '<div style="text-align: center; font-weight: bold;">{{C1}}</div>',
                "afmt": """
                    <div style="text-align: center;">
                        {{FrontSide}}
                        <hr id="answer">
                        <div>{{C2}}</div>
                        <br>
                        <div>{{Sheet}}</div>
                        <br>
                    </div>
                """,
            },
        ],
    )
    my_deck = genanki.Deck(
        1,
        "Grammaire Progressive",
    )

    for card in cards:
        note = genanki.Note(
            model=my_model,
            fields=[
                f"<b></b><br>{card[0]}",
                card[1],
                card[2],
            ],
        )
        my_deck.add_note(note)

    package = genanki.Package(my_deck)
    package.write_to_file("grammaire_progressive.apkg")


def main():
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        # Default: use current directory
        folder_path = "."
        print("No folder path provided. Using current directory.")
        print()
    
    result_list = xlsx_folder_to_list(folder_path)
    
    print(f"\nTotal rows processed: {len(result_list)}")
    
    # Convert to apkg
    list_to_apkg(result_list)
    


if __name__ == "__main__":
    result = main()

