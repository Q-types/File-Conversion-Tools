from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
import pandas as pd

file_path = input(f"Input path to your csv file: ",)

# Import data
df = pd.read_csv(file_path)

# Print head of data to ensure correct orientation
print(df.head())

# Keep orientation or transpose
print(f"Enter 1. Continue to produce docx? or 2. Transpose data?")
t = input()
if t == "2":
    df = df.T()

# Create a new Word Document
doc = Document()
doc.add_heading('Site Visit Records', level=1)

# Add a table
table = doc.add_table(rows=1, cols=2)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = 'Table Grid'

# Add table headers
hdr_cells = table.rows[0].cells
hdr_cells[0].text = 'Descriptor'
hdr_cells[1].text = 'Details'

# Populate the table with data
for index, row in df.iterrows():
    row_cells = table.add_row().cells
    row_cells[0].text = row['Descriptor']
    row_cells[1].text = row['Details']

# Save the document
export_path = r"C:\Users\DavidMcCann\Documents\Training\Site_Visit_Record_Full.docx"
doc.save(export_path)
print(f"Doc saved to {export_path}")

print("Do you want to make a reduced docx?")
r = input("Input yes or no: ", )
if r == "yes":
    # Filter for SIT, Sound Insulation Testing, LTA
    keywords = ["SIT", "Sound insulation testing", "LTA"]
    print("Current keywords are:")
    print(keywords)
    print("Enter 1. Keep keywords or 2. Change keywords")
    k = input()
    if k == "2":
        keywords = []
        keywords.append(input().strip().split(','))
    else:
        pass
    
    df_mark_row = df.index[
        (df["Descriptor"] == "Work Required") & 
        (df["Details"].str.contains('|'.join(keywords), case=False, na=False))
    ].tolist()

    expanded_iloc = set()
    for idx in df_mark_row:
        expanded_iloc.update(range(max(0, idx - 2), min(len(df), idx + 3)))  # Ensures indices remain within bounds

    df_reduced = df.iloc[sorted(expanded_iloc)]

    # Create a new Word Document
    docr = Document()
    docr.add_heading('Site Visit Records', level=1)

    # Add a table
    table = docr.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = 'Table Grid'

    # Add table headers
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Descriptor'
    hdr_cells[1].text = 'Details'

    # Populate the table with data
    for index, row in df_reduced.iterrows():
        row_cells = table.add_row().cells
        row_cells[0].text = row['Descriptor']
        row_cells[1].text = row['Details']
    
    # Save the document
    red_export_path = r"C:\Users\DavidMcCann\Documents\Training\Site_Visit_Record_Reduced.docx"
    docr.save(red_export_path)
    print(f"Doc saved to {red_export_path}")