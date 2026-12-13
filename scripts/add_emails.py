import pandas as pd

# === Load both CSVs ===
members = pd.read_csv("filtered_departments/with_names/yeniler_departmanlar.csv")  # Must contain "Phone Number"
mail_list = pd.read_csv("form_final.csv")  # Must contain "Telefon Numara", "Mail Adresiniz"

# === Normalize phone number formats (strip country codes, symbols, spaces) ===
def clean_number(num):
    num = str(num).replace(" ", "").replace("-", "").replace("(", "").replace(")", "")
    num = "".join(filter(str.isdigit, num))  # Keep only digits
    return num[-10:] if len(num) > 10 else num  # Keep last 10 digits

members["Phone Number Clean"] = members["Phone Number"].apply(clean_number)
mail_list["Telefon Numara Clean"] = mail_list["Telefon Numara"].apply(clean_number)

# === Merge based on cleaned phone numbers ===
merged_df = members.merge(
    mail_list[["Telefon Numara Clean", "Mail Adresiniz"]], 
    left_on="Phone Number Clean", 
    right_on="Telefon Numara Clean", 
    how="left"
)

# === Drop helper matching columns ===
merged_df.drop(columns=["Phone Number Clean", "Telefon Numara Clean"], inplace=True)

# === Save result ===
merged_df.to_csv("yeniler_with_mail.csv", index=False)

print("✅ Done! Saved as matched_emails.csv")
