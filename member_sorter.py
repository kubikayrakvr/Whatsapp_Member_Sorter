#!/usr/bin/env python3
"""
member_sorter.py
Single script to:
 - read yeniler.csv
 - split into department files based on target groups
 - clean phone numbers (remove country codes, non-digits)
 - create all_filter.csv with all cleaned data
 - add emails and names from form_final.csv
 - write result.xlsx, no_department.xlsx, no_name.xlsx
 - produce per-department <dept>_final.xlsx files with names and emails

Configure file paths in the SETTINGS section below.
"""
import pandas as pd
import csv
import re
import os
import sys

# Emoji in the progress messages need UTF-8 even on Windows consoles.
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

# =========================
# SETTINGS - edit if needed
# =========================
# Input file (raw WhatsApp export)
RAW_INPUT_FILE = "yeniler.csv"

# Department target groups (maps department name to its target group name)
DEPARTMENT_GROUPS = {
    "Mekanik": "AESK MEKANİK 2025-2026 YENİLER",
    "Elektrik": "AESK ELEKTRİK 2026 YENİLER",
    "Kompozit": "AESK KOMPOZİT 2026 YENİLER",
    "Organizasyon": "AESK ORGANİZASYON 2026 YENİLER",
    "Otonom": "AESK OTONOM 2026 YENİLER",
}

# General target group for all members
ALL_MEMBERS_GROUP = "AESK 2026 YENİLER"

# Columns to remove during filtering
COLUMNS_TO_REMOVE = {"is My Contact", "Contact's Public Display Name", "Saved Name", "Group Name"}

# Country codes to remove from phone numbers
COUNTRY_CODES_TO_REMOVE = ["90", "49"]

# form_final file that contains 'Telefon Numara', 'Mail Adresiniz', and (optionally) 'Adiniz' or 'Adınız'
FORM_FILE = "form_final.csv"

# Output directory
RESULTS_DIR = "results"

# Output filenames
ALL_FILTER_FILE = "all_filter.csv"
RESULT_FILE = os.path.join(RESULTS_DIR, "result.xlsx")
NO_DEPT_FILE = os.path.join(RESULTS_DIR, "no_department.xlsx")
NO_NAME_FILE = os.path.join(RESULTS_DIR, "no_name.xlsx")
# =========================


def clean_phone_number(number):
    """Clean phone number: remove non-digits, country codes, and leading zeros."""
    if not number:
        return ""
    
    # Remove all non-digit characters
    number = re.sub(r"\D", "", str(number))
    
    # Remove leading country codes
    for code in COUNTRY_CODES_TO_REMOVE:
        if number.startswith(code):
            number = number[len(code):]
            break  # Remove only one country code from start
    
    # Remove leading zero if present
    number = number.lstrip("0")
    
    return number


def split_into_departments():
    """Read yeniler.csv and split into department files + all_filter.csv"""
    if not os.path.exists(RAW_INPUT_FILE):
        raise FileNotFoundError(f"Input file '{RAW_INPUT_FILE}' not found!")
    
    print(f"Reading '{RAW_INPUT_FILE}'...")
    
    with open(RAW_INPUT_FILE, "r", encoding="utf-8") as infile:
        reader = csv.DictReader(infile)
        
        # Determine which columns to keep
        final_columns = [col for col in reader.fieldnames if col not in COLUMNS_TO_REMOVE]
        
        # Storage for different groups
        all_members = []
        dept_members = {dept: [] for dept in DEPARTMENT_GROUPS.keys()}
        
        for row in reader:
            group_name = row.get("Group Name", "").strip()
            
            # Clean phone number
            number = clean_phone_number(row.get("Phone Number", ""))
            row["Phone Number"] = number
            
            # Filter row to keep only desired columns
            filtered_row = {key: row[key] for key in final_columns}
            
            # Check if this row belongs to all members group
            if group_name == ALL_MEMBERS_GROUP:
                all_members.append(filtered_row)
            
            # Check if this row belongs to any department group
            for dept, target_group in DEPARTMENT_GROUPS.items():
                if group_name == target_group:
                    dept_members[dept].append(filtered_row)
    
    # Write all_filter.csv
    if all_members:
        with open(ALL_FILTER_FILE, "w", newline="", encoding="utf-8") as outfile:
            writer = csv.DictWriter(outfile, fieldnames=final_columns)
            writer.writeheader()
            writer.writerows(all_members)
        print(f"✅ Created '{ALL_FILTER_FILE}' with {len(all_members)} members")
    else:
        print(f"⚠ No members found for group '{ALL_MEMBERS_GROUP}'")
    
    # Write department files
    dept_files = {}
    for dept, members in dept_members.items():
        if members:
            filename = f"{dept.lower()}_filter.csv"
            dept_files[dept] = filename
            with open(filename, "w", newline="", encoding="utf-8") as outfile:
                writer = csv.DictWriter(outfile, fieldnames=final_columns)
                writer.writeheader()
                writer.writerows(members)
            print(f"✅ Created '{filename}' with {len(members)} members")
        else:
            print(f"⚠ No members found for department '{dept}' (group: {DEPARTMENT_GROUPS[dept]})")
            dept_files[dept] = None
    
    return dept_files


def ensure_results_dir():
    """Create results directory if it doesn't exist."""
    if not os.path.exists(RESULTS_DIR):
        os.makedirs(RESULTS_DIR)
        print(f"Created results directory: {RESULTS_DIR}")


def normalize_phone_keep_last10(value):
    """Return last 10 digits of the phone number after removing non-digits and country codes."""
    if pd.isna(value):
        return ""
    s = re.sub(r"\D", "", str(value))
    if not s:
        return ""
    # Keep last 10 digits
    if len(s) > 10:
        s = s[-10:]
    return s


def load_form_maps(form_file):
    """Load form_final.csv and return two dicts: phone->email and phone->name"""
    if not os.path.exists(form_file):
        print(f"⚠ Form file '{form_file}' not found. Email/name matching will be skipped.")
        return {}, {}

    form = pd.read_csv(form_file, dtype=str, keep_default_na=False).fillna("")
    
    # Possible column names
    phone_cols = [c for c in form.columns if c.lower() in ("telefon numara", "telefon_numara", "telefonnumara", "telefon")]
    email_cols = [c for c in form.columns if c.lower() in ("mail adresiniz", "mail_adresiniz", "mailadresiniz", "email", "e-posta", "eposta")]
    name_cols = [c for c in form.columns if c.lower() in ("adiniz", "adınız", "ad", "isim", "name")]

    if not phone_cols:
        raise KeyError(f"No phone column found in {form_file}. Columns: {form.columns.tolist()}")
    
    phone_col = phone_cols[0]
    email_col = email_cols[0] if email_cols else None
    name_col = name_cols[0] if name_cols else None

    # Normalize phone and build maps
    form["phone_clean"] = form[phone_col].apply(normalize_phone_keep_last10)
    phone_to_email = {}
    phone_to_name = {}

    for _, row in form.iterrows():
        p = row["phone_clean"]
        if not p:
            continue
        if email_col:
            email = row[email_col].strip()
            if email:
                phone_to_email[p] = email
        if name_col:
            nm = row[name_col].strip()
            if nm:
                phone_to_name[p] = nm

    print(f"Loaded form file '{form_file}': {len(phone_to_email)} emails, {len(phone_to_name)} names mapped.")
    return phone_to_email, phone_to_name


def load_department_sets(dept_files):
    """Return dict dept->set(phone_clean) from generated department files."""
    dept_sets = {}
    for dept, filepath in dept_files.items():
        if not filepath or not os.path.exists(filepath):
            print(f"⚠ Department file missing for {dept}")
            dept_sets[dept] = set()
            continue
        
        df = pd.read_csv(filepath, dtype=str, keep_default_na=False).fillna("")
        phone_cols = [c for c in df.columns if c.lower() in ("phone number", "phone_number", "phonenumber")]
        phone_col = phone_cols[0] if phone_cols else df.columns[-1]
        
        df["phone_clean"] = df[phone_col].apply(normalize_phone_keep_last10)
        phones = set([p for p in df["phone_clean"].tolist() if p])
        dept_sets[dept] = phones
        print(f"Loaded department '{dept}': {len(phones)} numbers from {filepath}")
    
    return dept_sets


def main():
    print("=" * 60)
    print("STEP 1: Split yeniler.csv into departments")
    print("=" * 60)
    
    try:
        dept_files = split_into_departments()
    except FileNotFoundError as e:
        print(f"❌ Error: {e}")
        return
    
    print("\n" + "=" * 60)
    print("STEP 2: Process all members and add emails/names")
    print("=" * 60)
    
    # Ensure results directory exists
    ensure_results_dir()

    # Check if all_filter.csv exists
    if not os.path.exists(ALL_FILTER_FILE):
        print(f"❌ Error: '{ALL_FILTER_FILE}' not found. Cannot proceed.")
        return

    # Load main members
    members = pd.read_csv(ALL_FILTER_FILE, dtype=str, keep_default_na=False).fillna("")
    print(f"Loaded '{ALL_FILTER_FILE}' with {len(members)} rows.")

    # Find phone column
    phone_cols_main = [c for c in members.columns if c.lower() in ("phone number", "phone_number", "phonenumber")]
    phone_col_main = phone_cols_main[0] if phone_cols_main else members.columns[-1]

    # Normalize phone in main members
    members["phone_clean_main"] = members[phone_col_main].apply(normalize_phone_keep_last10)

    # Load form_final maps
    phone_to_email, phone_to_name = load_form_maps(FORM_FILE)

    # Load department phone sets
    dept_sets = load_department_sets(dept_files)

    # Add department columns
    for dept in DEPARTMENT_GROUPS.keys():
        members[dept] = members["phone_clean_main"].apply(
            lambda p: dept if (p and p in dept_sets.get(dept, set())) else ""
        )

    # Add Mail Adresiniz column (if not present)
    mail_col_name = "Mail Adresiniz"
    if mail_col_name not in members.columns:
        members[mail_col_name] = ""
    
    # Fill email from phone_to_email if empty
    members[mail_col_name] = members.apply(
        lambda r: (phone_to_email.get(r["phone_clean_main"], r[mail_col_name])).strip() 
        if r["phone_clean_main"] else r[mail_col_name],
        axis=1,
    )

    # Fill Name column from phone_to_name if Name is empty
    name_col_candidates = [c for c in members.columns if c.lower() in ("name", "isim", "ad", "adiniz", "adınız")]
    if name_col_candidates:
        name_col = name_col_candidates[0]
    else:
        name_col = "Name"
        members[name_col] = ""
    
    members[name_col] = members[name_col].astype(str).apply(lambda x: x.strip())
    
    # Find Display Name column if it exists
    display_name_col = None
    display_name_candidates = [c for c in members.columns if c.lower() in ("display name", "display_name", "displayname")]
    if display_name_candidates:
        display_name_col = display_name_candidates[0]
    
    # Fill missing names: first try form, then fall back to Display Name
    members[name_col] = members.apply(
        lambda r: (phone_to_name.get(r["phone_clean_main"], r[name_col])).strip() 
        if not r[name_col] and r["phone_clean_main"] else r[name_col],
        axis=1,
    )
    
    if display_name_col:
        members[name_col] = members.apply(
            lambda r: r[display_name_col].strip() if not r[name_col] else r[name_col],
            axis=1,
        )

    # Save result to Excel
    output_df = members.drop(columns=["phone_clean_main"])
    output_df.to_excel(RESULT_FILE, index=False, engine='openpyxl')
    print(f"✅ Saved main result to '{RESULT_FILE}' ({len(output_df)} rows).")

    # Create no_department.xlsx
    dept_cols = list(DEPARTMENT_GROUPS.keys())
    for d in dept_cols:
        if d not in output_df.columns:
            output_df[d] = ""
    
    output_df[dept_cols] = output_df[dept_cols].astype(str).map(lambda x: x.strip())
    no_dept_df = output_df[output_df[dept_cols].eq("").all(axis=1)]
    no_dept_df.to_excel(NO_DEPT_FILE, index=False, engine='openpyxl')
    print(f"✅ Saved '{NO_DEPT_FILE}' with {len(no_dept_df)} rows (no department).")

    # Create no_name.xlsx
    output_df[name_col] = output_df[name_col].astype(str).apply(lambda x: x.strip())
    no_name_df = output_df[output_df[name_col] == ""]
    no_name_df.to_excel(NO_NAME_FILE, index=False, engine='openpyxl')
    print(f"✅ Saved '{NO_NAME_FILE}' with {len(no_name_df)} rows (no name).")

    # Produce per-department final xlsx files
    print("\n" + "=" * 60)
    print("STEP 3: Generate per-department final files")
    print("=" * 60)
    
    for dept, filepath in dept_files.items():
        if not filepath or not os.path.exists(filepath):
            print(f"⚠ Skipping per-department output for {dept}")
            continue
        
        df_dept = pd.read_csv(filepath, dtype=str, keep_default_na=False).fillna("")
        phone_cols = [c for c in df_dept.columns if c.lower() in ("phone number", "phone_number", "phonenumber")]
        phone_col = phone_cols[0] if phone_cols else df_dept.columns[-1]
        
        df_dept["phone_clean"] = df_dept[phone_col].apply(normalize_phone_keep_last10)
        
        # Add Name and Mail columns
        df_dept["Name"] = df_dept["phone_clean"].apply(lambda p: phone_to_name.get(p, ""))
        df_dept[mail_col_name] = df_dept["phone_clean"].apply(lambda p: phone_to_email.get(p, ""))
        
        # Drop helper column
        df_dept = df_dept.drop(columns=["phone_clean"])
        
        # Reorder columns: Name, Mail first, then rest
        cols = df_dept.columns.tolist()
        for col in ["Name", mail_col_name]:
            if col in cols:
                cols.remove(col)
        cols = ["Name", mail_col_name] + cols
        df_dept = df_dept[cols]
        
        # Save to results directory as Excel
        out_name = os.path.join(RESULTS_DIR, f"{dept}_final.xlsx")
        df_dept.to_excel(out_name, index=False, engine='openpyxl')
        
        matched_names = df_dept["Name"].astype(bool).sum()
        matched_emails = df_dept[mail_col_name].astype(bool).sum()
        print(f"✅ Saved '{out_name}' ({len(df_dept)} rows, {matched_names} names, {matched_emails} emails).")

    # Print summary
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    total = len(output_df)
    dept_assigned = total - len(no_dept_df)
    names_missing = len(no_name_df)
    emails_matched = output_df[mail_col_name].astype(bool).sum()
    
    print(f"Total rows processed: {total}")
    print(f"Assigned to at least one department: {dept_assigned}")
    print(f"No department rows: {len(no_dept_df)} (saved to {NO_DEPT_FILE})")
    print(f"Rows missing Name: {names_missing} (saved to {NO_NAME_FILE})")
    print(f"Rows with email: {emails_matched}")
    print(f"\nGenerated files:")
    print(f"  - {ALL_FILTER_FILE} (all members)")
    for dept, filepath in dept_files.items():
        if filepath:
            print(f"  - {filepath} (department filter)")
    print(f"  - {RESULTS_DIR}/ (final outputs)")
    print("\n✅ All done!")


if __name__ == "__main__":
    main()