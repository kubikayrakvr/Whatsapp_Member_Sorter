import pandas as pd
import re

def normalize_phone(phone):
    """Normalize phone number by removing all non-digit characters"""
    if pd.isna(phone):
        return ''
    return re.sub(r'\D', '', str(phone))

# Read the CSV files
csv1 = pd.read_csv('form_final.csv')  # CSV with "Telefon Numara" and "Adiniz"
csv2 = pd.read_csv('filtered_departments/mekanik_filter.csv')  # CSV with "Phone Number"

# Normalize phone numbers in both CSVs
csv1['normalized_phone'] = csv1['Telefon Numara'].apply(normalize_phone)
csv2['normalized_phone'] = csv2['Phone Number'].apply(normalize_phone)

# Create a mapping dictionary from phone number to name
phone_to_name = dict(zip(csv1['normalized_phone'], csv1['Adiniz']))

# Add Name column to csv2 based on matching phone numbers
csv2['Name'] = csv2['normalized_phone'].map(phone_to_name)

# Remove the temporary normalized_phone column
csv2 = csv2.drop('normalized_phone', axis=1)

# Reorder columns to put Name at the start
cols = csv2.columns.tolist()
cols.remove('Name')
csv2 = csv2[['Name'] + cols]

# Save the updated CSV
csv2.to_csv('mekanik_with_name.csv', index=False)

print(f"Processing complete!")
print(f"Total rows in CSV2: {len(csv2)}")
print(f"Matched rows: {csv2['Name'].notna().sum()}")
print(f"Unmatched rows: {csv2['Name'].isna().sum()}")
print(f"\nUpdated CSV saved as 'csv2_updated.csv'")