cat > apc_tracker_ejd_ejgd_v2.py << 'PY'
import os
import sqlite3
from datetime import datetime, date
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import pandas as pd

try:
    from tkcalendar import DateEntry  # type: ignore
    HAS_TKCALENDAR = True
except Exception:
    HAS_TKCALENDAR = False


APP_DIR = os.path.abspath(os.path.dirname(__file__))
DB_DIR = os.path.join(APP_DIR, "apc_dbs")
os.makedirs(DB_DIR, exist_ok=True)

JOURNALS = ["EJD", "EJGD"]


def today():
    return date.today().strftime("%Y-%m-%d")


def db_path(journal, year):
    safe_journal = str(journal).strip().upper()
    return os.path.join(DB_DIR, f"{safe_journal}_APC_{year}.db")


def ensure_schema(conn):
    conn.execute("""
    CREATE TABLE IF NOT EXISTS apc_records(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        acceptance_date TEXT NOT NULL,
        manuscript_id TEXT NOT NULL,
        article_title TEXT NOT NULL,
        authors TEXT NOT NULL,
        email_sent INTEGER NOT NULL DEFAULT 0,
        apc_received INTEGER NOT NULL DEFAULT 0,
        reminder_sent INTEGER NOT NULL DEFAULT 0,
        invoice_sent INTEGER NOT NULL DEFAULT 0
    )
    """)
    conn.execute("""
    CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_manuscript
    ON apc_records(manuscript_id)
    """)
    conn.commit()


class DB:
    def __init__(self, journal, year):
        self.conn = None
        self.set_context(journal, year)

    def set_context(self, journal, year):
        if self.conn is not None:
            try:
                self.conn.close()
            except Exception:
                pass
        self.journal = str(journal).strip().upper()
        self.year = int(year)
        self.path = db_path(self.journal, self.year)
        self.conn = sqlite3.connect(self.path)
        ensure_schema(self.conn)

    def fetch(self, where="", params=()):
        q = "SELECT * FROM apc_records"
        if where:
            q += " WHERE " + where
        q += " ORDER BY acceptance_date DESC, id DESC"
        return self.conn.execute(q, params).fetchall()

    def insert(self, r):
        self.conn.execute("""
        INSERT INTO apc_records(
            acceptance_date, manuscript_id, article_title, authors,
            email_sent, apc_received, reminder_sent, invoice_sent
        )
        VALUES(?,?,?,?,?,?,?,?)
        """, r)
        self.conn.commit()

    def update(self, rid, r):
        self.conn.execute("""
        UPDATE apc_records
        SET acceptance_date=?,
            manuscript_id=?,
            article_title=?,
            authors=?,
            email_sent=?,
            apc_received=?,
            reminder_sent=?,
            invoice_sent=?
        WHERE id=?
        """, (*r, rid))
        self.conn.commit()

    def delete(self, rid):
        self.conn.execute("DELETE FROM apc_records WHERE id=?", (rid,))
        self.conn.commit()


def yn_to_int(v: str) -> int:
    return 1 if v.strip().lower() in ("yes", "y", "1", "true") else 0


def int_to_yn(v: int) -> str:
    return "Yes" if int(v) == 1 else "No"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("APC Tracker – EJD + EJGD")
        self.geometry("1200x720")
        self.minsize(1050, 620)

        self.journal = tk.StringVar(value="EJD")
        self.year = tk.StringVar(value=str(date.today().year))
        self.search = tk.StringVar(value="")

        self.db = DB(self.journal.get(), int(self.year.get()))
        self.selected_id = None

        self.build_ui()
        self.load_all()

    def build_ui(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        ttk.Label(top, text="Journal").pack(side="left")
        ttk.Combobox(top, textvariable=self.journal, values=JOURNALS, width=7, state="readonly")\
            .pack(side="left", padx=6)

        ttk.Label(top, text="Year").pack(side="left", padx=(12, 0))
        ttk.Combobox(top, textvariable=self.year,
                     values=[str(i) for i in range(date.today().year - 5, date.today().year + 6)],
                     width=7, state="readonly")\
            .pack(side="left", padx=6)

        ttk.Button(top, text="Open/Create DB", command=self.change_db).pack(side="left", padx=6)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=12)

        ttk.Label(top, text="Search").pack(side="left")
        e = ttk.Entry(top, textvariable=self.search, width=30)
        e.pack(side="left", padx=6)
        e.bind("<Return>", lambda _e: self.load_search())

        ttk.Button(top, text="Search", command=self.load_search).pack(side="left")
        ttk.Button(top, text="Clear", command=self.clear_search).pack(side="left", padx=6)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=12)

        ttk.Button(top, text="All Records", command=self.load_all).pack(side="left")
        ttk.Button(top, text="Unpaid APC", command=self.filter_unpaid).pack(side="left", padx=6)
        ttk.Button(top, text="Reminder Needed", command=self.filter_reminder).pack(side="left", padx=6)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=12)

        ttk.Button(top, text="Export CSV", command=self.export_csv).pack(side="left")
        ttk.Button(top, text="Export Excel", command=self.export_excel).pack(side="left", padx=6)

        main = ttk.Frame(self, padding=10)
        main.pack(fill="both", expand=True)

        left = ttk.Frame(main)
        left.pack(side="left", fill="both", expand=True)

        right = ttk.LabelFrame(main, text="Record", padding=10)
        right.pack(side="right", fill="y", padx=(10, 0))

        cols = ("ID", "Date", "MID", "Title", "Authors", "Email", "APC", "Reminder", "Invoice")
        self.tree = ttk.Treeview(left, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)

        self.tree.column("ID", width=60, anchor="center")
        self.tree.column("Date", width=110, anchor="center")
        self.tree.column("MID", width=160)
        self.tree.column("Title", width=320)
        self.tree.column("Authors", width=240)
        for c in ("Email", "APC", "Reminder", "Invoice"):
            self.tree.column(c, width=110, anchor="center")

        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self.on_select())

        # Form fields
        ttk.Label(right, text="Acceptance Date (YYYY-MM-DD)").grid(row=0, column=0, sticky="w")
        self.f_date = tk.StringVar(value=today())
        if HAS_TKCALENDAR:
            DateEntry(right, textvariable=self.f_date, date_pattern="yyyy-mm-dd", width=18)\
                .grid(row=1, column=0, sticky="we", pady=(0, 10))
        else:
            ttk.Entry(right, textvariable=self.f_date).grid(row=1, column=0, sticky="we", pady=(0, 10))

        ttk.Label(right, text="Manuscript ID").grid(row=2, column=0, sticky="w")
        self.f_mid = tk.StringVar()
        ttk.Entry(right, textvariable=self.f_mid).grid(row=3, column=0, sticky="we", pady=(0, 10))

        ttk.Label(right, text="Article Title").grid(row=4, column=0, sticky="w")
        self.f_title = tk.StringVar()
        ttk.Entry(right, textvariable=self.f_title).grid(row=5, column=0, sticky="we", pady=(0, 10))

        ttk.Label(right, text="Author(s)").grid(row=6, column=0, sticky="w")
        self.f_auth = tk.StringVar()
        ttk.Entry(right, textvariable=self.f_auth).grid(row=7, column=0, sticky="we", pady=(0, 10))

        def yn_combo(lbl, var, r):
            ttk.Label(right, text=lbl).grid(row=r, column=0, sticky="w")
            ttk.Combobox(right, textvariable=var, values=["Yes", "No"], state="readonly")\
                .grid(row=r+1, column=0, sticky="we", pady=(0, 10))

        self.f_email = tk.StringVar(value="No")
        self.f_apc = tk.StringVar(value="No")
        self.f_rem = tk.StringVar(value="No")
        self.f_inv = tk.StringVar(value="No")

        yn_combo("Email Sent", self.f_email, 8)
        yn_combo("APC Payment Received", self.f_apc, 10)
        yn_combo("Reminder Sent", self.f_rem, 12)
        yn_combo("Invoice Sent", self.f_inv, 14)

        btns = ttk.Frame(right)
        btns.grid(row=16, column=0, sticky="we", pady=(10, 0))
        ttk.Button(btns, text="Add New", command=self.add).pack(fill="x")
        ttk.Button(btns, text="Update Selected", command=self.update).pack(fill="x", pady=6)
        ttk.Button(btns, text="Delete Selected", command=self.delete).pack(fill="x")
        ttk.Button(right, text="Clear Form", command=self.clear_form).grid(row=17, column=0, sticky="we", pady=(10, 0))

        right.columnconfigure(0, weight=1)

        self.status = tk.StringVar(value=self.status_text())
        ttk.Label(self, textvariable=self.status, padding=6).pack(fill="x")

    def status_text(self):
        return f"Journal: {self.db.journal} | Year: {self.db.year} | DB: {self.db.path}"

    def change_db(self):
        self.db.set_context(self.journal.get(), int(self.year.get()))
        self.status.set(self.status_text())
        self.selected_id = None
        self.load_all()

    def clear_tree(self):
        for i in self.tree.get_children():
            self.tree.delete(i)

    def show_rows(self, rows):
        self.clear_tree()
        for r in rows:
            # r columns: id, acceptance_date, manuscript_id, article_title, authors, email_sent, apc_received, reminder_sent, invoice_sent
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3], r[4],
                int_to_yn(r[5]), int_to_yn(r[6]), int_to_yn(r[7]), int_to_yn(r[8])
            ))

    def load_all(self):
        self.show_rows(self.db.fetch())

    def load_search(self):
        q = self.search.get().strip()
        if not q:
            self.load_all()
            return
        like = f"%{q}%"
        self.show_rows(self.db.fetch(
            "manuscript_id LIKE ? OR article_title LIKE ? OR authors LIKE ? OR acceptance_date LIKE ?",
            (like, like, like, like)
        ))

    def clear_search(self):
        self.search.set("")
        self.load_all()

    def filter_unpaid(self):
        self.show_rows(self.db.fetch("apc_received=0"))

    def filter_reminder(self):
        self.show_rows(self.db.fetch("email_sent=1 AND apc_received=0 AND reminder_sent=0"))

    def form_record(self):
        d = self.f_date.get().strip()
        mid = self.f_mid.get().strip()
        title = self.f_title.get().strip()
        auth = self.f_auth.get().strip()

        if not d or not mid or not title or not auth:
            raise ValueError("Please fill Date, Manuscript ID, Title, and Author(s).")

        datetime.strptime(d, "%Y-%m-%d")
        return (d, mid, title, auth,
                yn_to_int(self.f_email.get()),
                yn_to_int(self.f_apc.get()),
                yn_to_int(self.f_rem.get()),
                yn_to_int(self.f_inv.get()))

    def clear_form(self):
        self.selected_id = None
        self.f_date.set(today())
        self.f_mid.set("")
        self.f_title.set("")
        self.f_auth.set("")
        self.f_email.set("No")
        self.f_apc.set("No")
        self.f_rem.set("No")
        self.f_inv.set("No")
        self.tree.selection_remove(self.tree.selection())

    def on_select(self):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0], "values")
        self.selected_id = int(v[0])
        self.f_date.set(v[1])
        self.f_mid.set(v[2])
        self.f_title.set(v[3])
        self.f_auth.set(v[4])
        self.f_email.set(v[5])
        self.f_apc.set(v[6])
        self.f_rem.set(v[7])
        self.f_inv.set(v[8])

    def add(self):
        try:
            rec = self.form_record()
            # auto switch DB year based on acceptance_date
            acc_year = datetime.strptime(rec[0], "%Y-%m-%d").year
            if acc_year != self.db.year:
                self.year.set(str(acc_year))
                self.db.set_context(self.journal.get(), acc_year)
                self.status.set(self.status_text())

            self.db.insert(rec)
            self.load_all()
            self.clear_form()
            messagebox.showinfo("Added", "Record added.")
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate", "This Manuscript ID already exists in the selected journal+year DB.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def update(self):
        if self.selected_id is None:
            messagebox.showwarning("No selection", "Select a record first.")
            return
        try:
            rec = self.form_record()
            acc_year = datetime.strptime(rec[0], "%Y-%m-%d").year
            if acc_year != self.db.year:
                messagebox.showerror("Year mismatch", "Switch DB year (top bar) to match acceptance date, then update.")
                return
            self.db.update(self.selected_id, rec)
            self.load_all()
            messagebox.showinfo("Updated", "Record updated.")
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate", "This Manuscript ID already exists in the selected journal+year DB.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def delete(self):
        if self.selected_id is None:
            messagebox.showwarning("No selection", "Select a record first.")
            return
        if not messagebox.askyesno("Confirm", "Delete selected record?"):
            return
        try:
            self.db.delete(self.selected_id)
            self.load_all()
            self.clear_form()
            messagebox.showinfo("Deleted", "Record deleted.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def dataframe(self):
        rows = self.db.fetch()
        cols = ["id", "acceptance_date", "manuscript_id", "article_title", "authors",
                "email_sent", "apc_received", "reminder_sent", "invoice_sent"]
        df = pd.DataFrame(rows, columns=cols)
        df["email_sent"] = df["email_sent"].map(int_to_yn)
        df["apc_received"] = df["apc_received"].map(int_to_yn)
        df["reminder_sent"] = df["reminder_sent"].map(int_to_yn)
        df["invoice_sent"] = df["invoice_sent"].map(int_to_yn)
        df.rename(columns={
            "id": "ID",
            "acceptance_date": "Acceptance Date",
            "manuscript_id": "Manuscript ID",
            "article_title": "Article Title",
            "authors": "Author(s)",
            "email_sent": "Email Sent",
            "apc_received": "APC Payment Received",
            "reminder_sent": "Reminder Sent",
            "invoice_sent": "Invoice Sent"
        }, inplace=True)
        return df

    def export_csv(self):
        fn = f"{self.db.journal}_{self.db.year}_APC.csv"
        path = filedialog.asksaveasfilename(defaultextension=".csv", initialfile=fn)
        if not path:
            return
        self.dataframe().to_csv(path, index=False)
        messagebox.showinfo("Export", "CSV exported.")

    def export_excel(self):
        fn = f"{self.db.journal}_{self.db.year}_APC.xlsx"
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile=fn)
        if not path:
            return
        self.dataframe().to_excel(path, index=False)
        messagebox.showinfo("Export", "Excel exported.")


if __name__ == "__main__":
    App().mainloop()
PY