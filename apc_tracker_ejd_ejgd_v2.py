cd ~/apc-tracker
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


def today_ymd() -> str:
    return date.today().strftime("%Y-%m-%d")


def db_path(journal: str, year: int) -> str:
    safe = journal.strip().upper()
    return os.path.join(DB_DIR, f"{safe}_APC_{year}.db")


def ensure_schema(conn: sqlite3.Connection) -> None:
    conn.execute("""
        CREATE TABLE IF NOT EXISTS apc_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            acceptance_date TEXT NOT NULL,          -- YYYY-MM-DD
            manuscript_id TEXT NOT NULL,
            article_title TEXT NOT NULL,
            authors TEXT NOT NULL,
            email_sent INTEGER NOT NULL DEFAULT 0,  -- 0/1
            apc_received INTEGER NOT NULL DEFAULT 0,
            reminder_sent INTEGER NOT NULL DEFAULT 0,
            invoice_sent INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL DEFAULT (datetime('now'))
        );
    """)
    conn.execute("""
        CREATE UNIQUE INDEX IF NOT EXISTS idx_unique_manuscript
        ON apc_records(manuscript_id);
    """)
    conn.commit()


def yn_to_int(v: str) -> int:
    return 1 if v.strip().lower() in ("yes", "y", "1", "true") else 0


def int_to_yn(v: int) -> str:
    return "Yes" if int(v) == 1 else "No"


class APCDatabase:
    def __init__(self, journal: str, year: int):
        self.conn: sqlite3.Connection | None = None
        self.set_context(journal, year)

    def close(self):
        if self.conn is not None:
            try:
                self.conn.close()
            except Exception:
                pass
            self.conn = None

    def set_context(self, journal: str, year: int):
        self.close()
        self.journal = journal.strip().upper()
        self.year = int(year)
        self.path = db_path(self.journal, self.year)
        self.conn = sqlite3.connect(self.path)
        ensure_schema(self.conn)

    def fetch(self, where_sql: str = "", params: tuple = ()):
        assert self.conn is not None
        q = "SELECT * FROM apc_records"
        if where_sql:
            q += " WHERE " + where_sql
        q += " ORDER BY acceptance_date DESC, id DESC"
        return self.conn.execute(q, params).fetchall()

    def insert(self, rec: dict):
        assert self.conn is not None
        self.conn.execute("""
            INSERT INTO apc_records(
                acceptance_date, manuscript_id, article_title, authors,
                email_sent, apc_received, reminder_sent, invoice_sent
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            rec["acceptance_date"], rec["manuscript_id"], rec["article_title"], rec["authors"],
            rec["email_sent"], rec["apc_received"], rec["reminder_sent"], rec["invoice_sent"]
        ))
        self.conn.commit()

    def update(self, row_id: int, rec: dict):
        assert self.conn is not None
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
        """, (
            rec["acceptance_date"], rec["manuscript_id"], rec["article_title"], rec["authors"],
            rec["email_sent"], rec["apc_received"], rec["reminder_sent"], rec["invoice_sent"],
            row_id
        ))
        self.conn.commit()

    def delete(self, row_id: int):
        assert self.conn is not None
        self.conn.execute("DELETE FROM apc_records WHERE id=?", (row_id,))
        self.conn.commit()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("APC Payment Tracker (EJD + EJGD)")
        self.geometry("1200x720")
        self.minsize(1050, 620)

        self.current_year = date.today().year
        self.journal_var = tk.StringVar(value="EJD")
        self.year_var = tk.StringVar(value=str(self.current_year))
        self.search_var = tk.StringVar(value="")

        self.db = APCDatabase(self.journal_var.get(), self.current_year)
        self.selected_row_id: int | None = None

        self._build_ui()
        self.refresh_table()

    def _status_text(self) -> str:
        return f"Journal: {self.db.journal} | Year: {self.db.year} | DB: {self.db.path}"

    def _build_ui(self):
        top = ttk.Frame(self, padding=10)
        top.pack(fill="x")

        ttk.Label(top, text="Journal:").pack(side="left")
        ttk.Combobox(top, textvariable=self.journal_var, values=JOURNALS,
                     width=7, state="readonly").pack(side="left", padx=6)

        ttk.Label(top, text="Year:").pack(side="left", padx=(12, 0))
        years = [str(y) for y in range(self.current_year - 5, self.current_year + 6)]
        ttk.Combobox(top, textvariable=self.year_var, values=years,
                     width=7, state="readonly").pack(side="left", padx=6)

        ttk.Button(top, text="Open/Create DB", command=self.on_context_change)\
            .pack(side="left", padx=6)

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y", padx=12)

        ttk.Label(top, text="Search:").pack(side="left")
        e = ttk.Entry(top, textvariable=self.search_var, width=35)
        e.pack(side="left", padx=6)
        e.bind("<Return>", lambda _e: self.refresh_table())
        ttk.Button(top, text="Search", command=self.refresh_table).pack(side="left")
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

        cols = ("id", "acceptance_date", "manuscript_id", "article_title", "authors",
                "email_sent", "apc_received", "reminder_sent", "invoice_sent")

        self.tree = ttk.Treeview(left, columns=cols, show="headings", height=20)
        headings = {
            "id": "ID",
            "acceptance_date": "Acceptance Date",
            "manuscript_id": "Manuscript ID",
            "article_title": "Article Title",
            "authors": "Author(s)",
            "email_sent": "Email Sent",
            "apc_received": "APC Received",
            "reminder_sent": "Reminder Sent",
            "invoice_sent": "Invoice Sent",
        }
        for c in cols:
            self.tree.heading(c, text=headings[c])

        self.tree.column("id", width=60, anchor="center")
        self.tree.column("acceptance_date", width=115, anchor="center")
        self.tree.column("manuscript_id", width=160)
        self.tree.column("article_title", width=320)
        self.tree.column("authors", width=240)
        for c in ("email_sent", "apc_received", "reminder_sent", "invoice_sent"):
            self.tree.column(c, width=115, anchor="center")

        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda _e: self.on_select_row())

        # Form fields
        ttk.Label(right, text="Acceptance Date").grid(row=0, column=0, sticky="w")
        self.acceptance_var = tk.StringVar(value=today_ymd())
        if HAS_TKCALENDAR:
            DateEntry(right, textvariable=self.acceptance_var,
                      date_pattern="yyyy-mm-dd", width=18).grid(row=1, column=0, sticky="we", pady=(0, 10))
        else:
            ttk.Entry(right, textvariable=self.acceptance_var).grid(row=1, column=0, sticky="we", pady=(0, 10))
            ttk.Label(right, text="(Install tkcalendar for calendar picker)").grid(row=2, column=0, sticky="w", pady=(-6, 10))

        ttk.Label(right, text="Manuscript ID").grid(row=3, column=0, sticky="w")
        self.mid_var = tk.StringVar()
        ttk.Entry(right, textvariable=self.mid_var).grid(row=4, column=0, sticky="we", pady=(0, 10))

        ttk.Label(right, text="Article Title").grid(row=5, column=0, sticky="w")
        self.title_var = tk.StringVar()
        ttk.Entry(right, textvariable=self.title_var).grid(row=6, column=0, sticky="we", pady=(0, 10))

        ttk.Label(right, text="Author(s)").grid(row=7, column=0, sticky="w")
        self.authors_var = tk.StringVar()
        ttk.Entry(right, textvariable=self.authors_var).grid(row=8, column=0, sticky="we", pady=(0, 10))

        def yn_combo(lbl, var, r):
            ttk.Label(right, text=lbl).grid(row=r, column=0, sticky="w")
            ttk.Combobox(right, textvariable=var, values=["Yes", "No"],
                         state="readonly", width=18).grid(row=r+1, column=0, sticky="we", pady=(0, 10))

        self.email_sent_var = tk.StringVar(value="No")
        self.apc_received_var = tk.StringVar(value="No")
        self.reminder_var = tk.StringVar(value="No")
        self.invoice_var = tk.StringVar(value="No")

        yn_combo("Email Sent", self.email_sent_var, 9)
        yn_combo("APC Payment Received", self.apc_received_var, 11)
        yn_combo("Reminder Sent", self.reminder_var, 13)
        yn_combo("Invoice Sent", self.invoice_var, 15)

        btns = ttk.Frame(right)
        btns.grid(row=17, column=0, sticky="we", pady=(12, 0))
        ttk.Button(btns, text="Add New", command=self.add_record).pack(fill="x")
        ttk.Button(btns, text="Update Selected", command=self.update_record).pack(fill="x", pady=6)
        ttk.Button(btns, text="Delete Selected", command=self.delete_record).pack(fill="x")
        ttk.Separator(right).grid(row=18, column=0, sticky="we", pady=12)
        ttk.Button(right, text="Clear Form", command=self.clear_form).grid(row=19, column=0, sticky="we")

        right.columnconfigure(0, weight=1)

        self.status_var = tk.StringVar(value=self._status_text())
        ttk.Label(self, textvariable=self.status_var, padding=6).pack(fill="x")

    def on_context_change(self):
        journal = self.journal_var.get().strip().upper()
        try:
            year = int(self.year_var.get())
        except Exception:
            messagebox.showerror("Invalid Year", "Please select a valid year.")
            return
        self.db.set_context(journal, year)
        self.status_var.set(self._status_text())
        self.clear_form()
        self.refresh_table()

    def clear_search(self):
        self.search_var.set("")
        self.refresh_table()

    def clear_form(self):
        self.selected_row_id = None
        self.acceptance_var.set(today_ymd())
        self.mid_var.set("")
        self.title_var.set("")
        self.authors_var.set("")
        self.email_sent_var.set("No")
        self.apc_received_var.set("No")
        self.reminder_var.set("No")
        self.invoice_var.set("No")
        self.tree.selection_remove(self.tree.selection())

    def form_to_record(self) -> dict:
        acceptance_date = self.acceptance_var.get().strip()
        manuscript_id = self.mid_var.get().strip()
        article_title = self.title_var.get().strip()
        authors = self.authors_var.get().strip()

        if not acceptance_date or not manuscript_id or not article_title or not authors:
            raise ValueError("Please fill Acceptance Date, Manuscript ID, Article Title, and Author(s).")

        datetime.strptime(acceptance_date, "%Y-%m-%d")

        return {
            "acceptance_date": acceptance_date,
            "manuscript_id": manuscript_id,
            "article_title": article_title,
            "authors": authors,
            "email_sent": yn_to_int(self.email_sent_var.get()),
            "apc_received": yn_to_int(self.apc_received_var.get()),
            "reminder_sent": yn_to_int(self.reminder_var.get()),
            "invoice_sent": yn_to_int(self.invoice_var.get()),
        }

    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        q = self.search_var.get().strip()
        if not q:
            rows = self.db.fetch()
        else:
            like = f"%{q}%"
            rows = self.db.fetch(
                "manuscript_id LIKE ? OR article_title LIKE ? OR authors LIKE ? OR acceptance_date LIKE ?",
                (like, like, like, like)
            )

        for r in rows:
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3], r[4],
                int_to_yn(r[5]), int_to_yn(r[6]), int_to_yn(r[7]), int_to_yn(r[8]),
            ))

    def load_all(self):
        self.search_var.set("")
        self.refresh_table()

    def filter_unpaid(self):
        self.search_var.set("")
        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in self.db.fetch("apc_received=0"):
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3], r[4],
                int_to_yn(r[5]), int_to_yn(r[6]), int_to_yn(r[7]), int_to_yn(r[8]),
            ))

    def filter_reminder(self):
        self.search_var.set("")
        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in self.db.fetch("email_sent=1 AND apc_received=0 AND reminder_sent=0"):
            self.tree.insert("", "end", values=(
                r[0], r[1], r[2], r[3], r[4],
                int_to_yn(r[5]), int_to_yn(r[6]), int_to_yn(r[7]), int_to_yn(r[8]),
            ))

    def on_select_row(self):
        sel = self.tree.selection()
        if not sel:
            return
        v = self.tree.item(sel[0], "values")
        self.selected_row_id = int(v[0])
        self.acceptance_var.set(v[1])
        self.mid_var.set(v[2])
        self.title_var.set(v[3])
        self.authors_var.set(v[4])
        self.email_sent_var.set(v[5])
        self.apc_received_var.set(v[6])
        self.reminder_var.set(v[7])
        self.invoice_var.set(v[8])

    def add_record(self):
        try:
            rec = self.form_to_record()
            acc_year = datetime.strptime(rec["acceptance_date"], "%Y-%m-%d").year
            if acc_year != self.db.year:
                self.year_var.set(str(acc_year))
                self.db.set_context(self.db.journal, acc_year)
                self.status_var.set(self._status_text())

            self.db.insert(rec)
            self.refresh_table()
            self.clear_form()
            messagebox.showinfo("Added", "Record added successfully.")
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate Manuscript ID",
                                 "This Manuscript ID already exists in the selected journal+year DB.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def update_record(self):
        if self.selected_row_id is None:
            messagebox.showwarning("No selection", "Please select a row to update.")
            return
        try:
            rec = self.form_to_record()
            acc_year = datetime.strptime(rec["acceptance_date"], "%Y-%m-%d").year
            if acc_year != self.db.year:
                messagebox.showerror(
                    "Year Mismatch",
                    "Acceptance date year does not match the currently open DB year.\n"
                    "Please switch Year on top bar to the correct year DB, then update."
                )
                return

            self.db.update(self.selected_row_id, rec)
            self.refresh_table()
            messagebox.showinfo("Updated", "Record updated successfully.")
        except sqlite3.IntegrityError:
            messagebox.showerror("Duplicate Manuscript ID",
                                 "This Manuscript ID already exists in the selected journal+year DB.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def delete_record(self):
        if self.selected_row_id is None:
            messagebox.showwarning("No selection", "Please select a row to delete.")
            return
        if not messagebox.askyesno("Confirm Delete", "Are you sure you want to delete the selected record?"):
            return
        try:
            self.db.delete(self.selected_row_id)
            self.refresh_table()
            self.clear_form()
            messagebox.showinfo("Deleted", "Record deleted.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def dataframe(self) -> pd.DataFrame:
        rows = self.db.fetch()
        cols = ["id", "acceptance_date", "manuscript_id", "article_title", "authors",
                "email_sent", "apc_received", "reminder_sent", "invoice_sent", "created_at"]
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
            "invoice_sent": "Invoice Sent",
            "created_at": "Created At",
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
    app = App()
    app.mainloop()
PY
