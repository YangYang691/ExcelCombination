import pandas as pd

# --- File Paths ---
file1 = "matched_data2.xlsx"   # First file: has Invoice No but empty Business Date
file2 = "202511 - Report.xlsx"   # Second file: has Invoice No and Business Date
output_file = "file1_with_business_date.xlsx"

# --- Load Excel Files ---
df1 = pd.read_excel(file1, sheet_name='Matched Data', dtype=str)   # Contains Reference but empty Business Date
df2 = pd.read_excel(file2, sheet_name='AR (IRIS-4)', dtype=str)   # Contains Reference + Business Date

# --- Merge Based on Reference (Invoice No) ---
# Assumes column name is "Reference" – change if needed
merged_df = df1.merge(
    df2[['Reference (Invoice No)', 'Business Date']],   # Only take needed columns
    on='Reference (Invoice No)',
    how='left'   # keep all rows from df1
)

# --- Insert the Business Date into df1 Business Date column ---
# If File1 column is empty, this fills it
merged_df['Business Date_x'] = merged_df['Business Date_y']

# Rename column correctly
merged_df = merged_df.rename(columns={
    'Business Date_x': 'Business Date'
})

# Drop unused column
merged_df = merged_df.drop(columns=['Business Date_y'])

# Save output
merged_df.to_excel(output_file, index=False)

print("Done! Updated file saved as:", output_file)
