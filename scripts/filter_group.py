import csv
import re

input_file = "yeniler.csv"
output_file = "all_filter.csv"
target_group = "AESK 2026 YENİLER"

columns_to_remove = {"is My Contact", "Contact's Public Display Name", "Saved Name", "Group Name"}
country_codes_to_remove = ["90", "49"]  # Remove these from the start

with open(input_file, "r", encoding="utf-8") as infile, open(output_file, "w", newline="", encoding="utf-8") as outfile:
    reader = csv.DictReader(infile)
    final_columns = [col for col in reader.fieldnames if col not in columns_to_remove]
    writer = csv.DictWriter(outfile, fieldnames=final_columns)
    writer.writeheader()

    for row in reader:
        if row.get("Group Name", "").strip() == target_group:
            number = row.get("Phone Number", "").strip()

            # Remove all non-digit characters
            number = re.sub(r"\D", "", number)

            # Remove leading country codes
            for code in country_codes_to_remove:
                if number.startswith(code):
                    number = number[len(code):]
                    break  # Remove only one country code from start

            # Remove leading zero if present
            number = number.lstrip("0")

            row["Phone Number"] = number

            filtered_row = {key: row[key] for key in final_columns}
            writer.writerow(filtered_row)

print(f"Done! Saved cleaned file to: {output_file}")
