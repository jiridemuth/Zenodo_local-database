import tkinter as tk
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from tkinter import filedialog, messagebox
import pandas as pd
import json
import webbrowser
import os
import sys
import requests
import unicodedata
from datetime import datetime # Added for automatic date

def strip_accents(s):
    """Removes accents (diacritics) from a string for searching."""
    if not s: return ""
    return ''.join(c for c in unicodedata.normalize('NFD', s)
                   if unicodedata.category(c) != 'Mn')

class ZenodoMasterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Zenodo RDM Master Tool")
        self.root.geometry("1000x600")
        
        self.db_file = "zenodo_db.xlsx"
        self.api_url = "https://zenodo.org/api/records"
        self.token = self.load_token()
        
        self.authors_db = pd.DataFrame()
        self.grants_db = pd.DataFrame()
        
        self.selected_author_full_names = set()
        self.selected_grant_numbers = set()
        
        self.load_database()
        self.setup_ui()

    def load_token(self):
        if getattr(sys, 'frozen', False):
            base_path = os.path.dirname(sys.executable)
        else:
            base_path = os.path.dirname(os.path.abspath(__file__))
        
        token_path = os.path.join(base_path, "token.txt")
        if os.path.exists(token_path):
            with open(token_path, "r", encoding="utf-8") as f:
                return f.read().strip()
        return None

    def load_database(self):
        if os.path.exists(self.db_file):
            try:
                self.authors_db = pd.read_excel(self.db_file, sheet_name="Authors").fillna("")
                self.grants_db = pd.read_excel(self.db_file, sheet_name="Grants").fillna("")
                if "family_name" not in self.authors_db.columns:
                    self.authors_db["family_name"] = ""
                if "given_name" not in self.authors_db.columns:
                    self.authors_db["given_name"] = ""
                self.authors_db = self.authors_db.sort_values(by='family_name', ignore_index=True)
            except Exception:
                self.create_empty_db()
        else:
            self.create_empty_db()

    def create_empty_db(self):
        self.authors_db = pd.DataFrame(columns=["family_name", "given_name", "affiliation", "orcid", "role"])
        self.grants_db = pd.DataFrame(columns=["funder", "grant_number", "grant_title"])

    def save_database(self):
        try:
            with pd.ExcelWriter(self.db_file, engine='openpyxl') as writer:
                self.authors_db.to_excel(writer, sheet_name="Authors", index=False)
                self.grants_db.to_excel(writer, sheet_name="Grants", index=False)
        except PermissionError:
            messagebox.showerror("Error", "Please close 'zenodo_db.xlsx' first!")

    def setup_ui(self):
        container = tb.Frame(self.root, padding=20)
        container.pack(fill=BOTH, expand=YES)

        db_frame = tb.Labelframe(container, text=" Database Management ", padding=10)
        db_frame.pack(fill=X, pady=10)

        tb.Button(db_frame, text="📥 Import JSON to Database", bootstyle=INFO, command=self.import_json_to_db).pack(side=LEFT, padx=5)
        tb.Button(db_frame, text="📂 Open Excel File", bootstyle=SECONDARY, command=self.open_excel).pack(side=LEFT, padx=5)

        selection_frame = tb.Frame(container)
        selection_frame.pack(fill=BOTH, expand=YES, pady=10)

        # AUTHORS UI
        auth_frame = tb.Labelframe(selection_frame, text=" Select Authors ", padding=10)
        auth_frame.pack(side=LEFT, fill=BOTH, expand=YES, padx=(0, 5))
        self.auth_search = tb.Entry(auth_frame)
        self.auth_search.pack(fill=X, pady=5)
        self.auth_search.bind('<KeyRelease>', lambda e: self.filter_authors())
        self.auth_listbox = tk.Listbox(auth_frame, height=10, selectmode=MULTIPLE, exportselection=False)
        self.auth_listbox.pack(fill=BOTH, expand=YES)
        self.auth_listbox.bind('<<ListboxSelect>>', self.on_author_click)

        # GRANTS UI
        grant_frame = tb.Labelframe(selection_frame, text=" Select Grants ", padding=10)
        grant_frame.pack(side=LEFT, fill=BOTH, expand=YES, padx=(5, 0))
        self.grant_search = tb.Entry(grant_frame)
        self.grant_search.pack(fill=X, pady=5)
        self.grant_search.bind('<KeyRelease>', lambda e: self.filter_grants())
        self.grant_listbox = tk.Listbox(grant_frame, height=10, selectmode=MULTIPLE, exportselection=False)
        self.grant_listbox.pack(fill=BOTH, expand=YES)
        self.grant_listbox.bind('<<ListboxSelect>>', self.on_grant_click)

        self.filter_authors()
        self.filter_grants()

        tb.Label(container, text="Publication Title:").pack(anchor=W, pady=(10, 0))
        self.title_entry = tb.Entry(container)
        self.title_entry.pack(fill=X, pady=5)

        actions_bottom = tb.Frame(container)
        actions_bottom.pack(fill=X, pady=20)

        tb.Button(actions_bottom, text="📄 Create TXT (Preview)", bootstyle=INFO, command=self.generate_debug_txt).pack(side=LEFT, padx=5)
        tb.Button(actions_bottom, text="🚀 CREATE ZENODO RECORD", bootstyle=SUCCESS, command=self.create_record).pack(side=LEFT, fill=X, expand=YES, padx=5)

    def open_excel(self):
        if os.path.exists(self.db_file): os.startfile(self.db_file)

    def filter_authors(self):
        term = strip_accents(self.auth_search.get().lower())
        self.auth_listbox.delete(0, END)
        for _, row in self.authors_db.iterrows():
            full_name = f"{row['family_name']}, {row['given_name']}".strip(", ")
            if term in strip_accents(full_name.lower()):
                self.auth_listbox.insert(END, f"{full_name} ({row['affiliation']})")
                if full_name in self.selected_author_full_names:
                    self.auth_listbox.select_set(END)

    def filter_grants(self):
        term = strip_accents(self.grant_search.get().lower())
        self.grant_listbox.delete(0, END)
        for _, row in self.grants_db.iterrows():
            g_num = str(row['grant_number'])
            if term in strip_accents(g_num.lower()) or term in strip_accents(str(row['grant_title']).lower()):
                self.grant_listbox.insert(END, f"{g_num} - {row['grant_title'][:40]}")
                if g_num in self.selected_grant_numbers:
                    self.grant_listbox.select_set(END)

    def on_author_click(self, event):
        indices = self.auth_listbox.curselection()
        visible_items = [self.auth_listbox.get(i).split(" (")[0] for i in range(self.auth_listbox.size())]
        selected_in_view = [self.auth_listbox.get(i).split(" (")[0] for i in indices]
        for item in visible_items:
            if item in selected_in_view: self.selected_author_full_names.add(item)
            elif item in self.selected_author_full_names: self.selected_author_full_names.remove(item)
        if self.auth_search.get() != "":
            self.auth_search.delete(0, END)
            self.filter_authors()

    def on_grant_click(self, event):
        indices = self.grant_listbox.curselection()
        visible_items = [self.grant_listbox.get(i).split(" - ")[0] for i in range(self.grant_listbox.size())]
        selected_in_view = [self.grant_listbox.get(i).split(" - ")[0] for i in indices]
        for item in visible_items:
            if item in selected_in_view: self.selected_grant_numbers.add(item)
            elif item in self.selected_grant_numbers: self.selected_grant_numbers.remove(item)
        if self.grant_search.get() != "":
            self.grant_search.delete(0, END)
            self.filter_grants()

    def build_payload(self):
        temp_df = self.authors_db.copy()
        temp_df['full_name'] = (temp_df['family_name'] + ", " + temp_df['given_name']).str.strip(", ")
        final_authors = temp_df[temp_df['full_name'].isin(self.selected_author_full_names)].to_dict('records')
        final_grants = self.grants_db[self.grants_db['grant_number'].astype(str).isin(self.selected_grant_numbers)].to_dict('records')

        creators = []
        for a in final_authors:
            creators.append({
                "person_or_org": {
                    "family_name": a['family_name'],
                    "given_name": a['given_name'],
                    "type": "personal",
                    "identifiers": [{"scheme": "orcid", "identifier": a['orcid']}] if a['orcid'] else []
                },
                "affiliations": [{"name": a['affiliation']}],
                "role": {"id": a['role']}
            })

        funding = []
        for g in final_grants:
            funding.append({
                "funder": {"name": g['funder']},
                "award": {"number": str(g['grant_number']), "title": {"en": g['grant_title']}}
            })

        return {
            "metadata": {
                "title": self.title_entry.get() or "Imported via Master Tool",
                "publication_date": datetime.now().strftime('%Y-%m-%d'), # Current System Date
                "resource_type": {"id": "publication-article"},
                "creators": creators,
                "funding": funding,
                "publisher": "Zenodo",
                "rights": [ # Automatic CC BY 4.0 License
                    {
                        "id": "cc-by-4.0",
                        "title": {"en": "Creative Commons Attribution 4.0 International"},
                        "description": {"en": "The Creative Commons Attribution license allows re-distribution and re-use of a licensed work on the condition that the creator is appropriately credited."},
                        "props": {
                            "scheme": "spdx",
                            "url": "https://creativecommons.org/licenses/by/4.0/legalcode"
                        }
                    }
                ]
            },
            "access": {"record": "public", "files": "public"},
            "files": {"enabled": True}
        }

    def generate_debug_txt(self):
        payload = self.build_payload()
        try:
            with open("payload_preview.txt", "w", encoding="utf-8") as f:
                f.write(json.dumps(payload, indent=4, ensure_ascii=False))
            os.startfile("payload_preview.txt")
        except Exception as e: messagebox.showerror("Error", str(e))

    def import_json_to_db(self):
        path = filedialog.askopenfilename(filetypes=[("JSON files", "*.json")])
        if not path: return
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            src = data.get('metadata', {})
            new_auths = []
            for c in src.get("creators", []):
                p_org = c.get("person_or_org", {})
                f_name = p_org.get("family_name", "")
                g_name = p_org.get("given_name", "")
                if not f_name and p_org.get("name"):
                    parts = p_org.get("name").split(", ", 1)
                    f_name = parts[0]
                    g_name = parts[1] if len(parts) > 1 else ""
                orcid = next((i["identifier"] for i in p_org.get("identifiers", []) if i["scheme"] == "orcid"), "")
                if f_name:
                    new_auths.append({
                        "family_name": f_name,
                        "given_name": g_name,
                        "affiliation": c.get("affiliations", [{}])[0].get("name", "") if c.get("affiliations") else "",
                        "orcid": orcid,
                        "role": c.get("role", {}).get("id", "researcher")
                    })
            new_grnts = []
            for g in src.get("funding", []):
                award = g.get("award", {})
                new_grnts.append({
                    "funder": g.get("funder", {}).get("name", ""),
                    "grant_number": award.get("number", ""),
                    "grant_title": award.get("title", {}).get("en", str(award.get("title", ""))) if isinstance(award.get("title"), dict) else str(award.get("title", ""))
                })
            if new_auths:
                self.authors_db = pd.concat([self.authors_db, pd.DataFrame(new_auths)]).drop_duplicates(subset=['family_name', 'given_name', 'orcid'])
            if new_grnts:
                self.grants_db = pd.concat([self.grants_db, pd.DataFrame(new_grnts)]).drop_duplicates(subset=['grant_number'])
            self.authors_db = self.authors_db.sort_values(by='family_name', ignore_index=True)
            self.save_database()
            self.filter_authors()
            self.filter_grants()
            messagebox.showinfo("Success", "Database updated!")
        except Exception as e: messagebox.showerror("Error", str(e))

    def create_record(self):
        if not self.token: return
        payload = self.build_payload()
        headers = {"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"}
        try:
            r = requests.post(self.api_url, json=payload, headers=headers)
            if r.status_code == 201: webbrowser.open(r.json()['links']['self_html'])
            else: messagebox.showerror("API Error", r.text)
        except Exception as e: messagebox.showerror("Error", str(e))

if __name__ == "__main__":
    app_root = tb.Window(themename="litera")
    ZenodoMasterApp(app_root)
    app_root.mainloop()
