# =====================================================================
# NEMO API MASTER TOOL - 11 SCRIPTS COMBINED
# This code is written for transferring data from Badger lab management software to Nemo-CE.
# You need changes based on your lab setting.
# Last updated: February 2026
# =====================================================================

import json
import requests
import pandas as pd
from urllib.parse import urljoin
from tkinter import Tk
from tkinter.filedialog import askopenfilename, asksaveasfilename
from tkinter import messagebox
import openpyxl
from collections import defaultdict
from pathlib import Path
from datetime import datetime

# ────────────────────────────────────────────────
# GLOBAL CONFIGURATION
# ────────────────────────────────────────────────
BASE_URL = "https://nemo.columbia.edu/api/"
TOKEN    = "Your Token"   # ← CHANGE IF NEEDED
HEADERS  = {
    "Authorization": f"Token {TOKEN}",
    "Content-Type": "application/json",
    "Accept": "application/json"
}

TIMEOUT           = 90
DRY_RUN_DEFAULT   = True

# Type mappings
ACCOUNT_TYPE_NAMES = {1: "CDG", 2: "Industry", 3: "External Academic", 4: "Local", 5: "Staff"}
ACCOUNT_TO_PROJECT_TYPE = {1:2, 2:5, 3:4, 4:3, 5:6}
PROJECT_TYPE_TO_USER_TYPE = {2:1, 3:1, 4:2, 5:4}

QUALIFIED_ON_DEFAULT = "2026-03-01"
QUALIFICATION_LEVEL_DEFAULT = 1

# ────────────────────────────────────────────────
# SHARED HELPERS
# ────────────────────────────────────────────────

def fetch_all(endpoint: str, quiet=False):
    items = []
    url = urljoin(BASE_URL, endpoint)
    page = 0
    while url:
        page += 1
        if not quiet:
            print(f"Fetching {endpoint} - page {page}...")
        try:
            r = requests.get(url, headers=HEADERS, timeout=TIMEOUT)
            r.raise_for_status()
            data = r.json()
            if isinstance(data, list):
                items.extend(data)
                url = None
            else:
                items.extend(data.get("results", []))
                url = data.get("next")
        except Exception as e:
            if not quiet:
                print(f"Error on {endpoint} page {page}: {e}")
            break
    if not quiet:
        print(f"→ Fetched {len(items)} items from {endpoint}")
    return items


def normalize(s: str | None) -> str:
    if not s: return ""
    return " ".join(str(s).strip().split()).upper()


def select_excel_file(title="Select Excel file"):
    root = Tk(); root.withdraw()
    path = askopenfilename(title=title, filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
    return Path(path) if path else None


def select_save_file(default_name, ext=".json", title="Save as"):
    root = Tk(); root.withdraw()
    path = asksaveasfilename(title=title, initialfile=default_name, defaultextension=ext,
                             filetypes=[(f"{ext[1:].upper()} files", f"*{ext}"), ("All", "*.*")])
    return Path(path) if path else None


# ────────────────────────────────────────────────
# 1. Check Missing Projects (COLUM accounts vs Projects)
# ────────────────────────────────────────────────
def check_missing_projects():
    print("\n[1] Checking COLUM accounts vs existing projects\n")
    projects = fetch_all("projects/")
    project_names = {normalize(p.get("name")) for p in projects if p.get("name")}

    accounts = fetch_all("accounts/")
    missing = []
    found = 0

    for acc in accounts:
        name = acc.get("name", "").strip()
        if name.upper().startswith("COLUM"):
            if normalize(name) in project_names:
                found += 1
            else:
                missing.append(acc)

    print(f"Total COLUM accounts : {len(missing)+found:3d}")
    print(f"With matching project: {found:3d}")
    print(f"Missing project      : {len(missing):3d}\n")

    if missing:
        out = Path("missing_projects_accounts.json")
        with out.open("w", encoding="utf-8") as f:
            json.dump(missing, f, indent=2)
        print(f"Saved missing accounts to: {out}")


# ────────────────────────────────────────────────
# 2. Convert Tool Rates Excel → JSON
# ────────────────────────────────────────────────
def convert_tool_rates():
    print("\n[2] Convert Tool Rates Excel → JSON\n")
    excel = select_excel_file("Select Rates-nemo-import.xlsx")
    if not excel: return

    out = select_save_file(excel.stem + ".json")
    if not out: return

    print(f"Reading: {excel}")
    print(f"Saving:  {out}\n")

    try:
        df = pd.read_excel(excel, sheet_name="Report")
    except Exception as e:
        print(f"Excel read error: {e}")
        return

    records = []
    for _, row in df.iterrows():
        if pd.isna(row.get("type_name")) and pd.isna(row.get("tool_name")):
            continue

        rec = {
            "id": None if pd.isna(row.get("id")) else int(row["id"]) if str(row["id"]).isdigit() else row["id"],
            "type_name": str(row.get("type_name", "Tool usage")).strip(),
            "category_name": str(row.get("category_name", "")).strip() or None,
            "tool_name": str(row.get("tool_name", "")).strip() or None,
            "amount": f"{float(row.get('amount', 0)):.2f}",
            "effective_date": str(row.get("effective_date")) if pd.notna(row.get("effective_date")) else None,
            "flat": bool(row.get("flat", False)),
            "daily": bool(row.get("daily", False)),
            "minimum_charge": f"{float(row.get('minimum_charge', 0)):.2f}" if pd.notna(row.get("minimum_charge")) else None,
            "deleted": bool(row.get("deleted", False)),
            "type": int(row.get("type", 1)),
            "category": int(row.get("category")) if pd.notna(row.get("category")) else None,
            "tool": int(row.get("tool")) if pd.notna(row.get("tool")) else None,
        }
        records.append(rec)

    with out.open("w", encoding="utf-8") as f:
        json.dump(records, f, indent=4)

    print(f"Success! {len(records)} records saved to {out}")


# ────────────────────────────────────────────────
# 3. Add New Users from Excel
# ────────────────────────────────────────────────
def add_new_users():
    print("\n[3] Add New Users from Excel (D=username, E=first, F=last, G=email, I=project)\n")
    excel = select_excel_file("Select Excel with new users")
    if not excel: return

    try:
        wb = openpyxl.load_workbook(excel, data_only=True)
        sheet = wb.active
    except Exception as e:
        messagebox.showerror("Excel Error", str(e))
        return

    excel_users = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if len(row) <= 8: continue
        username    = str(row[3]).strip() if row[3] else None
        first_name  = str(row[4]).strip() if row[4] else None
        last_name   = str(row[5]).strip() if row[5] else None
        email       = str(row[6]).strip().lower() if row[6] else None
        proj_name   = str(row[8]).strip() if row[8] else None

        if not all([username, first_name, last_name, email, proj_name]):
            continue

        excel_users.append({
            "username": username,
            "first_name": first_name,
            "last_name": last_name,
            "email": email,
            "project_name": proj_name
        })

    if not excel_users:
        print("No valid rows found.")
        return

    projects = fetch_all("projects/")
    proj_lookup = {}
    for p in projects:
        name = p.get("name", "").strip()
        if name:
            proj_lookup[normalize(name)] = {
                "id": p["id"],
                "contact_email": p.get("contact_email", "").strip().lower(),
                "project_types": p.get("project_types", [])
            }

    new_users = []
    for u in excel_users:
        key = normalize(u["project_name"])
        if key not in proj_lookup:
            print(f"Project not found: {u['project_name']} → skip {u['username']}")
            continue

        proj = proj_lookup[key]
        if u["email"] == proj["contact_email"]:
            print(f"Skip {u['username']} — email matches project contact")
            continue

        ptypes = proj["project_types"]
        user_type = PROJECT_TYPE_TO_USER_TYPE.get(ptypes[0] if ptypes else 1, 1)

        user_obj = {
            "id": None,
            "user_documents": [],
            "username": u["username"],
            "first_name": u["first_name"],
            "last_name": u["last_name"],
            "email": u["email"],
            "domain": "",
            "notes": "",
            "badge_number": None,
            "access_expiration": None,
            "is_active": True,
            "is_staff": False,
            "is_user_office": False,
            "is_accounting_officer": False,
            "is_service_personnel": False,
            "is_technician": False,
            "is_facility_manager": False,
            "is_superuser": False,
            "training_required": False,
            "date_joined": "2026-02-06T12:00:00-05:00",
            "last_login": None,
            "type": user_type,
            "onboarding_phases": [],
            "safety_trainings": [],
            "physical_access_levels": [],
            "groups": [],
            "user_permissions": [],
            "qualifications": [],
            "projects": [proj["id"]],
            "managed_projects": [],
            "managed_accounts": [],
            "managed_users": [],
            "gender_name": None,
            "race_name": None,
            "ethnicity_name": None,
            "education_level_name": None
        }
        new_users.append(user_obj)

    if new_users:
        out = select_save_file("new_users_to_create.json")
        if out:
            with out.open("w", encoding="utf-8") as f:
                json.dump(new_users, f, indent=4)
            print(f"Saved {len(new_users)} users to {out}")
    else:
        print("No new users to create.")


# ────────────────────────────────────────────────
# 4. Generate Projects from COLUM Accounts
# ────────────────────────────────────────────────
def generate_projects_from_accounts():
    print("\n[4] Generate Projects from COLUM Accounts\n")
    accounts = fetch_all("accounts/")
    colum_accounts = [a for a in accounts if a.get("name", "").upper().startswith("COLUM")]

    if not colum_accounts:
        print("No COLUM accounts found.")
        return

    users = fetch_all("users/")
    email_to_user = {u["email"].lower(): u for u in users if u.get("email")}

    projects_to_create = []
    skipped = 0

    existing_projects = {normalize(p["name"]) for p in fetch_all("projects/")}

    for acc in colum_accounts:
        name = acc["name"].strip()
        acc_id = acc["id"]
        acc_type = acc.get("type", 4)

        pi = None
        for u in users:
            if name.split()[-1].lower() in (u.get("username", "") + u.get("email", "")).lower():
                pi = u
                break

        if not pi:
            skipped += 1
            continue

        uid = pi["id"]
        full_name = f"{pi.get('first_name','')} {pi.get('last_name','')}".strip()
        email = pi.get("email", "")

        proj_type = ACCOUNT_TO_PROJECT_TYPE.get(acc_type, 3)
        proposed_name = name

        if normalize(proposed_name) in existing_projects:
            print(f"SKIP (exists): {proposed_name}")
            skipped += 1
            continue

        project = {
            "id": None,
            "principal_investigators": [uid],
            "users": [uid],
            "name": proposed_name,
            "application_identifier": ACCOUNT_TYPE_NAMES.get(acc_type, "Unknown"),
            "start_date": "2026-02-06",
            "active": True,
            "allow_consumable_withdrawals": True,
            "allow_staff_charges": True,
            "account": acc_id,
            "discipline": None,
            "project_types": [proj_type],
            "only_allow_tools": [],
            "project_name": None,
            "contact_name": full_name,
            "contact_phone": None,
            "contact_email": email,
            "expires_on": None,
            "addressee": f"{full_name}\r\n{email}",
            "comments": "Auto-created to match COLUM account",
            "no_charge": False,
            "no_tax": False,
            "no_cap": False,
            "category": 2,
            "institution": None,
            "department": None,
            "staff_host": None
        }
        projects_to_create.append(project)

    if projects_to_create:
        out = select_save_file("projects_to_create.json")
        if out:
            with out.open("w", encoding="utf-8") as f:
                json.dump(projects_to_create, f, indent=4)
            print(f"Saved {len(projects_to_create)} projects to {out}")
    else:
        print("No projects generated.")


# ────────────────────────────────────────────────
# 5. Edit Project Category & Remove Auto-Comment
# ────────────────────────────────────────────────
def edit_project_category():
    print("\n[5] Edit Project Category & Remove Auto-Comment\n")
    projects = fetch_all("projects/")
    to_update = []

    for p in projects:
        pid = p.get("id")
        if not pid: continue

        ptypes = p.get("project_types", [])
        current_cat = p.get("category")
        comments = p.get("comments", "")

        if not ptypes: continue
        ptype = ptypes[0]

        target_cat = {2:3, 3:3, 4:1, 5:2}.get(ptype)
        changes = {}

        if target_cat and current_cat != target_cat:
            changes["category"] = target_cat

        if "Auto-created to match COLUM account" in comments:
            new_comments = comments.replace("Auto-created to match COLUM account", "").strip()
            if new_comments != comments:
                changes["comments"] = new_comments

        if changes:
            to_update.append({
                "id": pid,
                "name": p.get("name", "—")[:60],
                "types": ptypes,
                "current_cat": current_cat,
                "target_cat": changes.get("category"),
                "changes": changes
            })

    if not to_update:
        print("No projects need changes.")
        return

    print(f"Found {len(to_update)} projects to update:")
    for u in to_update:
        print(f"  {u['id']} | {u['name']}")
        print(f"     {u['types']} → category {u['current_cat']} → {u['target_cat']}")
        print(f"     Changes: {u['changes']}")

    if DRY_RUN_DEFAULT:
        print("\nDRY RUN active — no changes made.")
        return

    confirm = input("\nType YES to PATCH changes: ").strip().upper()
    if confirm != "YES":
        print("Aborted.")
        return

    success = failed = 0
    for item in to_update:
        try:
            url = urljoin(BASE_URL, f"projects/{item['id']}/")
            r = requests.patch(url, headers=HEADERS, json=item["changes"], timeout=30)
            r.raise_for_status()
            success += 1
            print(f"Updated {item['id']}")
        except Exception as e:
            failed += 1
            print(f"Failed {item['id']}: {e}")

    print(f"\nSuccess: {success}   Failed: {failed}")


# ────────────────────────────────────────────────
# 6. Edit Tool Billing Rates (undelete + fix category)
# ────────────────────────────────────────────────
def edit_tool_billing_rates():
    print("\n[6] Edit Tool Billing Rates (undelete + fix category)\n")
    rates = fetch_all("billing/rates/")
    to_update = []
    skipped = 0

    for r in rates:
        if r.get("type_name") == "Consumable/Supply":
            skipped += 1
            continue

        changes = {}
        if r.get("deleted") is True:
            changes["deleted"] = False
        if r.get("category_name") is None:
            changes["category_name"] = "Base Rate (Internal)"
        if r.get("category") is None:
            changes["category"] = 3

        if changes:
            to_update.append({
                "id": r["id"],
                "tool": r.get("tool_name", "—"),
                "changes": changes
            })

    print(f"Found {len(to_update)} rates to fix (skipped {skipped} consumables)")

    if DRY_RUN_DEFAULT:
        print("DRY RUN — preview only")
        for u in to_update:
            print(f"  {u['id']} | {u['tool']} → {u['changes']}")
        return

    confirm = input("Type YES to apply: ").strip().upper()
    if confirm != "YES": return

    success = failed = 0
    for item in to_update:
        try:
            url = urljoin(BASE_URL, f"billing/rates/{item['id']}/")
            r = requests.patch(url, headers=HEADERS, json=item["changes"], timeout=30)
            r.raise_for_status()
            success += 1
        except Exception as e:
            failed += 1
            print(f"Failed {item['id']}: {e}")

    print(f"\nSuccess: {success}   Failed: {failed}")


# ────────────────────────────────────────────────
# 7. Edit Qualifications (PATCH/POST)
# ────────────────────────────────────────────────
def edit_qualifications():
    print("\n[7] Edit / Add Qualifications from JSON\n")
    json_path = askopenfilename(title="Select edited qualifications.json", filetypes=[("JSON", "*.json")])
    if not json_path: return

    try:
        with open(json_path, "r", encoding="utf-8") as f:
            edited = json.load(f)
    except Exception as e:
        print(f"Error reading JSON: {e}")
        return

    current = fetch_all("qualifications/")
    current_dict = {(q["user"], q["tool"]): q for q in current}

    updated = created = 0

    for e in edited:
        key = (e["user"], e["tool"])
        if key in current_dict:
            c = current_dict[key]
            diffs = {}
            for k in ["qualified_on", "qualification_level"]:
                if e.get(k) != c.get(k):
                    diffs[k] = e[k]

            if diffs:
                try:
                    url = urljoin(BASE_URL, f"qualifications/{c['id']}/")
                    r = requests.patch(url, headers=HEADERS, json=diffs, timeout=30)
                    r.raise_for_status()
                    updated += 1
                except Exception as e:
                    print(f"PATCH failed for {key}: {e}")
        else:
            try:
                url = urljoin(BASE_URL, "qualifications/")
                r = requests.post(url, headers=HEADERS, json=e, timeout=30)
                r.raise_for_status()
                created += 1
            except Exception as e:
                print(f"POST failed for {key}: {e}")

    print(f"Updated: {updated}   Created: {created}")


# ────────────────────────────────────────────────
# 8. Add Managed Accounts (from Excel)
# ────────────────────────────────────────────────
def add_managed_accounts():
    print("\n[8] Add Managed Accounts from Excel (H=account, J=email)\n")
    excel = select_excel_file("Select Excel file")
    if not excel: return

    try:
        wb = openpyxl.load_workbook(excel, data_only=True)
        sheet = wb.active
    except Exception as e:
        print(f"Excel error: {e}")
        return

    email_to_acc = defaultdict(set)
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if len(row) <= 9: continue
        acc_name = str(row[7]).strip() if row[7] else None   # H
        email    = str(row[9]).strip().lower() if row[9] else None  # J
        if acc_name and email:
            email_to_acc[email].add(acc_name)

    users = fetch_all("users/")
    email_to_user = {u["email"].lower(): u for u in users if u.get("email")}

    accounts = fetch_all("accounts/")
    name_to_id = {normalize(a["name"]): a["id"] for a in accounts if a.get("name")}

    updated = 0
    for email, names in email_to_acc.items():
        if email not in email_to_user: continue
        user = email_to_user[email]
        current = set(user.get("managed_accounts", []))

        desired = {name_to_id.get(normalize(n)) for n in names if normalize(n) in name_to_id}
        to_add = desired - current

        if not to_add: continue

        new_list = sorted(current | desired)

        if DRY_RUN_DEFAULT:
            print(f"DRY RUN - would update {user['id']} ({email}) → add {to_add}")
            continue

        try:
            url = urljoin(BASE_URL, f"users/{user['id']}/")
            r = requests.patch(url, headers=HEADERS, json={"managed_accounts": new_list}, timeout=30)
            r.raise_for_status()
            updated += 1
            print(f"Updated user {user['id']}")
        except Exception as e:
            print(f"Failed user {user['id']}: {e}")

    print(f"Users updated: {updated}")


# ────────────────────────────────────────────────
# 9. Create Accounts JSON from Excel
# ────────────────────────────────────────────────
def create_accounts_json():
    print("\n[9] Create Accounts JSON from Excel (A=name, B=type)\n")
    excel = select_excel_file("Select account-list Excel")
    if not excel: return

    out = select_save_file("accounts.json")
    if not out: return

    try:
        wb = openpyxl.load_workbook(excel, data_only=True)
        sheet = wb.active
    except Exception as e:
        print(f"Excel error: {e}")
        return

    accounts = []
    seen = set()
    id_counter = 1

    for row in sheet.iter_rows(min_row=1, values_only=True):
        if len(row) < 2: continue
        name = str(row[0]).strip() if row[0] else None
        typ  = row[1]

        if not name: continue

        try:
            typ = int(typ)
        except:
            typ = 2

        key = (name, typ)
        if key in seen: continue
        seen.add(key)

        accounts.append({
            "id": id_counter,
            "name": name,
            "note": "",
            "start_date": None,
            "active": True,
            "type": typ
        })
        id_counter += 1

    with out.open("w", encoding="utf-8") as f:
        json.dump(accounts, f, indent=4)

    print(f"Created {len(accounts)} accounts → saved to {out}")


# ────────────────────────────────────────────────
# 10. Compare Two Account JSON Files
# ────────────────────────────────────────────────
def compare_account_jsons():
    print("\n[10] Compare Two Account JSON Files\n")
    root = Tk(); root.withdraw()

    f1 = askopenfilename(title="Select first accounts JSON")
    if not f1: return
    f2 = askopenfilename(title="Select second accounts JSON")
    if not f2: return

    def load_names(p):
        with open(p, encoding="utf-8") as f:
            data = json.load(f)
        names = {" ".join(str(d.get("name","")).strip().split()) for d in (data if isinstance(data,list) else [data]) if d.get("name")}
        return names

    n1 = load_names(f1)
    n2 = load_names(f2)

    common = n1 & n2

    print(f"\nCommon account names: {len(common)}\n")
    if common:
        for n in sorted(common):
            print(n)
    else:
        print("No common names found.")


# ────────────────────────────────────────────────
# 11. Generate Qualifications Entries from Excel
# ────────────────────────────────────────────────
def generate_qualifications():
    print("\n[11] Generate Qualifications Entries from Excel\n")
    print("Expected columns: B = tool ID, G = user email\n")

    excel = select_excel_file("Select Excel (tool ID col B, email col G)")
    if not excel: return

    out = select_save_file("qualifications_to_create.json")
    if not out: return

    try:
        df = pd.read_excel(excel, header=None, dtype=str)
        tool_col = df.iloc[:, 1]   # B = index 1
        email_col = df.iloc[:, 6]  # G = index 6
    except Exception as e:
        print(f"Excel read error: {e}")
        return

    users = fetch_all("users/", quiet=True)
    user_by_email = {u["email"].lower(): u["id"] for u in users if u.get("email")}

    tools = fetch_all("tools/", quiet=True)
    valid_tool_ids = {str(t["id"]) for t in tools}

    qualifications = []
    skipped_no_user = []
    skipped_invalid_tool = []

    for tool_raw, email_raw in zip(tool_col, email_col):
        tool_id = str(tool_raw).strip()
        email = str(email_raw).strip().lower()

        if not tool_id or not email:
            continue

        if tool_id not in valid_tool_ids:
            skipped_invalid_tool.append((tool_id, email))
            continue

        user_id = user_by_email.get(email)
        if user_id is None:
            skipped_no_user.append(email)
            continue

        entry = {
            "id": None,
            "qualified_on": QUALIFIED_ON_DEFAULT,
            "user": user_id,
            "tool": int(tool_id),
            "qualification_level": QUALIFICATION_LEVEL_DEFAULT,
        }
        qualifications.append(entry)

    print("\n" + "═"*70)
    print(f"Rows processed          : {len(tool_col)}")
    print(f"Qualifications generated : {len(qualifications)}")
    print(f"Skipped - no user        : {len(skipped_no_user)}")
    print(f"Skipped - invalid tool   : {len(skipped_invalid_tool)}")
    print("═"*70)

    if qualifications:
        with out.open("w", encoding="utf-8") as f:
            json.dump(qualifications, f, indent=2)
        print(f"Saved to: {out}")
    else:
        print("No valid qualifications to save.")


# ────────────────────────────────────────────────
# MAIN MENU
# ────────────────────────────────────────────────
def main_menu():
    while True:
        print("\n" + "═"*70)
        print("          NEMO API MASTER TOOL  (2026)")
        print("═"*70)
        print(" 1. Check Missing Projects (COLUM)")
        print(" 2. Convert Tool Rates Excel → JSON")
        print(" 3. Add New Users from Excel")
        print(" 4. Generate Projects from COLUM Accounts")
        print(" 5. Edit Project Category & Comments")
        print(" 6. Edit Tool Billing Rates")
        print(" 7. Edit Qualifications (JSON)")
        print(" 8. Add Managed Accounts (Excel)")
        print(" 9. Create Accounts JSON from Excel")
        print("10. Compare Two Account JSON Files")
        print("11. Generate Qualifications from Excel (tool B, email G)")
        print(" 0. Exit")
        print("═"*70)

        ch = input("Choose (0-11): ").strip()

        if   ch == "1": check_missing_projects()
        elif ch == "2": convert_tool_rates()
        elif ch == "3": add_new_users()
        elif ch == "4": generate_projects_from_accounts()
        elif ch == "5": edit_project_category()
        elif ch == "6": edit_tool_billing_rates()
        elif ch == "7": edit_qualifications()
        elif ch == "8": add_managed_accounts()
        elif ch == "9": create_accounts_json()
        elif ch == "10": compare_account_jsons()
        elif ch == "11": generate_qualifications()
        elif ch == "0":
            print("\nGoodbye!\n")
            break
        else:
            print("Invalid choice.")

if __name__ == "__main__":
    try:
        main_menu()
    except KeyboardInterrupt:
        print("\n\nExited by user.")
    except Exception as e:
        print(f"\nUnexpected error: {e}")
