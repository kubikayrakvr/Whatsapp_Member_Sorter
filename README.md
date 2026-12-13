# WhatsApp Member Sorter

Turns a WhatsApp group member export into clean, per-department Excel lists, with names and emails matched from a sign-up form.

I built it to organize new members of a university engineering team. Everyone joins a general WhatsApp group and one or more department groups (Mechanical, Electrical, Composites, Organization, Autonomous), and fills in a Google Form. Matching those by hand for hundreds of people was slow and error-prone.

## What it does
1. **Reads a WhatsApp group export** (CSV, one row per member per group).
2. **Cleans the phone numbers:** strips symbols, country codes (`+90`, `+49`) and leading zeros, so the same person matches everywhere.
3. **Splits members by department**, based on which department groups they're in.
4. **Fills in names and emails** from the sign-up form (Google Forms CSV), matched by phone number.
5. **Writes Excel reports** to `results/`:
   - `result.xlsx`: everyone, with a column per department
   - `<Department>_final.xlsx`: one list per department, name and email first
   - `no_department.xlsx`: people in the general group but no department group
   - `no_name.xlsx`: people whose name couldn't be found

## Quick start
```bash
pip install -r requirements.txt
cp examples/*.csv .        # fake sample data to try it out
python member_sorter.py
```

To use it on your own groups, edit the `SETTINGS` block at the top of `member_sorter.py`: the input file names, the general group name, and the department → group name mapping.

## Input formats
**Group export** (`yeniler.csv`), e.g. from a WhatsApp contact-export browser extension:

| Country Code | Country | Contact's Public Display Name | Phone Number | is My Contact | Saved Name | Group Name |
|---|---|---|---|---|---|---|

**Sign-up form** (`form_final.csv`): needs `Telefon Numara` (phone), `Mail Adresiniz` (email) and `Adiniz` (name). Other columns are ignored.

The files in [`examples/`](examples) are made-up people and numbers.

## Other scripts
`scripts/` holds the smaller single-step tools the main script grew out of:

| Script | What it does |
|---|---|
| `scrape_group_members.py` | Opens WhatsApp Web with Selenium and saves a group's member names to CSV |
| `filter_group.py` | Keeps one group's rows from an export and cleans the phone numbers |
| `match_names.py` | Adds names from the form to a department list |
| `add_emails.py` | Adds emails from the form to a member list |

## Privacy
Member lists contain personal data. The `.gitignore` keeps every `.csv` and `.xlsx` out of the repo except the fake samples. Keep it that way if you fork this.
