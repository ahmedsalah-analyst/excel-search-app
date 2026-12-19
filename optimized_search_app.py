import pandas as pd
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import mysql.connector # type: ignore
from mysql.connector import Error # type: ignore

class SearchApp:
    def __init__(self, root):
        self.root = root
        self.root.attributes('-fullscreen', True)
        self.root.title("بحث متقدم")
        self.root.configure(bg='#B1F0F7')

        self.df = None
        self.excel_file = None
        self.sheet_names = []
        self.search_after_id = None
        self.current_column_start = 0  # For column scrolling window

        # Controls for max rows and columns to display
        self.max_rows = 10
        self.max_columns = 5  # default max columns to show

        self.mysql_tables = []  # Store MySQL tables
        self.mysql_combox = None  # Combobox for MySQL tables
        self.mysql_config = None  # بيانات الاتصال (عشان نجيب بيانات الجدول لما يتختار)
        self.mysql_max_rows = 100000  # أقصى عدد صفوف بيتجاب من الجدول

        self.setup_ui()

    def setup_ui(self):
        self.root.columnconfigure((0, 1, 2, 3, 4, 5, 6), weight=1)
        self.root.rowconfigure(5, weight=1)

        self.load_button = tk.Button(self.root, text="اختر ملف", font=("Arial", 14), command=self.load_file, bg='#FADA7A', fg='#343a40')
        self.load_button.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

        self.mysql_button = tk.Button(self.root, text="تحميل جداول MySQL", font=("Arial", 14), command=self.load_mysql_tables, bg='#A7D3F7', fg='#343a40')
        self.mysql_button.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")

        # زرار خروج (البرنامج على الشاشة كلها) — و Esc برضه بيقفله
        self.exit_button = tk.Button(self.root, text="خروج", font=("Arial", 14), command=self.root.destroy, bg='#F7A8A8', fg='#343a40')
        self.exit_button.grid(row=0, column=7, padx=10, pady=10, sticky="nsew")
        self.root.bind("<Escape>", lambda e: self.root.destroy())

        self.search_bar = tk.Entry(self.root, font=("Arial", 16), bg='#F5F0CD', fg='#343a40', borderwidth=2, relief='solid', state='disabled')
        self.search_bar.grid(row=1, column=0, padx=10, pady=10, sticky="nsew", columnspan=2)
        self.search_bar.bind("<KeyRelease>", self.update_display)

        self.combox = ttk.Combobox(self.root, font=("Arial", 16), state='disabled')
        self.combox.grid(row=1, column=2, padx=10, pady=10, sticky="nsew")
        self.combox.bind("<<ComboboxSelected>>", lambda e: self.load_sheet(self.combox.get(), self.header_option))

        self.mysql_combox = ttk.Combobox(self.root, font=("Arial", 16), state='disabled')
        self.mysql_combox.grid(row=1, column=3, padx=10, pady=10, sticky="nsew")
        self.mysql_combox.bind("<<ComboboxSelected>>", self.on_mysql_table_selected)

        # Controls for max rows and columns
        tk.Label(self.root, text="عدد الصفوف للعرض:", font=("Arial", 12), bg='#B1F0F7').grid(row=1, column=4, sticky="e")
        self.rows_spinbox = tk.Spinbox(self.root, from_=1, to=1000, width=5, font=("Arial", 12), command=self.on_rows_columns_change)
        self.rows_spinbox.grid(row=1, column=5, sticky="w")
        self.rows_spinbox.delete(0, tk.END)
        self.rows_spinbox.insert(0, str(self.max_rows))

        tk.Label(self.root, text="عدد الأعمدة للعرض:", font=("Arial", 12), bg='#B1F0F7').grid(row=1, column=6, sticky="e")
        self.columns_spinbox = tk.Spinbox(self.root, from_=1, to=50, width=5, font=("Arial", 12), command=self.on_rows_columns_change)
        self.columns_spinbox.grid(row=1, column=7, sticky="w")
        self.columns_spinbox.delete(0, tk.END)
        self.columns_spinbox.insert(0, str(self.max_columns))

        # Treeview for displaying data
        self.tree = ttk.Treeview(self.root, height=10)
        self.tree.grid(row=2, column=0, padx=10, pady=10, sticky="nsew", columnspan=8)

        self.scrollbar_y = ttk.Scrollbar(self.root, orient="vertical", command=self.tree.yview)
        self.scrollbar_y.grid(row=2, column=8, sticky="ns")
        self.tree.configure(yscrollcommand=self.scrollbar_y.set)

        # Buttons to scroll columns left and right
        self.left_button = tk.Button(self.root, text="←", font=("Arial", 14), command=self.scroll_columns_left, state='disabled')
        self.left_button.grid(row=3, column=6, sticky="e", padx=5, pady=5)

        self.right_button = tk.Button(self.root, text="→", font=("Arial", 14), command=self.scroll_columns_right, state='disabled')
        self.right_button.grid(row=3, column=7, sticky="w", padx=5, pady=5)

        style = ttk.Style()
        style.configure("Treeview", background="white", foreground="black", fieldbackground="white")
        style.map('Treeview', background=[('selected', '#347083')])
        style.configure("Treeview.Heading", font=('Arial', 12, 'bold'))

        self.tree.tag_configure('oddrow', background='#ffffff')
        self.tree.tag_configure('evenrow', background='#e6f0ff')

    def on_rows_columns_change(self):
        try:
            new_max_rows = int(self.rows_spinbox.get())
            new_max_columns = int(self.columns_spinbox.get())
            if new_max_rows != self.max_rows or new_max_columns != self.max_columns:
                self.max_rows = new_max_rows
                self.max_columns = new_max_columns
                self.current_column_start = 0  # reset column scroll on change
                self.update_display()
        except ValueError:
            pass  # ignore invalid input

    def load_file(self):
        file_path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls"), ("CSV files", "*.csv")])
        if not file_path:
            return
        try:
            # أول صف في الشيت هو العناوين الحقيقية
            self.header_option = 0
            if file_path.endswith(('.xlsx', '.xls')):
                self.excel_file = pd.ExcelFile(file_path)
                self.sheet_names = self.excel_file.sheet_names
                self.combox['values'] = self.sheet_names
                self.combox.current(0)
                self.combox.config(state='readonly')
                self.load_sheet(self.sheet_names[0], self.header_option)
            elif file_path.endswith('.csv'):
                self.excel_file = None
                self.sheet_names = []
                self.df = pd.read_csv(file_path, header=self.header_option)
                self.df.columns = self.clean_columns(self.df.columns)
                self.current_column_start = 0
                self.combox['values'] = []
                self.combox.set('')
                self.combox.config(state='disabled')
                self.search_bar.config(state='normal')
                self.display_results(self.df)
            else:
                messagebox.showerror("خطأ", "نوع الملف غير مدعوم")
        except Exception as e:
            messagebox.showerror("خطأ في تحميل الملف", str(e))

    def load_sheet(self, sheet_name, header_option=None):
        try:
            self.df = self.excel_file.parse(sheet_name, header=header_option)
            self.df.columns = self.clean_columns(self.df.columns)
            self.current_column_start = 0
            self.search_bar.config(state='normal')
            self.display_results(self.df)
        except Exception as e:
            messagebox.showerror("خطأ في تحميل الورقة", str(e))

    @staticmethod
    def clean_columns(columns):
        """العناوين الحقيقية — والعمود اللي ملوش عنوان بياخد «عمود N»، والمكرر بياخد رقم."""
        out, seen = [], {}
        for i, c in enumerate(columns):
            name = str(c).strip()
            if not name or name.startswith("Unnamed:") or name == "nan":
                name = f"عمود {i + 1}"
            if name in seen:
                seen[name] += 1
                name = f"{name} ({seen[name]})"
            else:
                seen[name] = 1
            out.append(name)
        return out

    def update_display(self, event=None):
        if self.search_after_id is not None:
            self.root.after_cancel(self.search_after_id)
        self.search_after_id = self.root.after(300, self.perform_search)

    def perform_search(self):
        self.search_after_id = None
        if self.df is None:
            return
        query = self.search_bar.get().lower()
        if not query:
            self.display_results(self.df.head(self.max_rows))  # limit to max_rows for performance
            return
        # regex=False: الرموز زي ( و [ و * بتتدوّر عليها كنص عادي بدل ما تعمل error
        mask = self.df.astype(str).apply(lambda col: col.str.contains(query, case=False, na=False, regex=False))
        filtered = self.df[mask.any(axis=1)]
        self.display_results(filtered.head(self.max_rows))  # limit to max_rows for performance

    def display_results(self, data):
        self.tree.delete(*self.tree.get_children())
        if data.empty:
            return
        # Determine columns to display based on current_column_start and max_columns
        all_columns = list(data.columns)
        end_col = self.current_column_start + self.max_columns
        visible_columns = all_columns[self.current_column_start:end_col]

        self.tree["columns"] = visible_columns
        self.tree["show"] = "headings"
        for col in visible_columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=100, anchor='w')

        for i, (_, row) in enumerate(data.iterrows()):
            if i >= self.max_rows:
                break
            row_values = [row[col] for col in visible_columns]
            tag = 'oddrow' if i % 2 == 0 else 'evenrow'
            self.tree.insert("", "end", values=row_values, tags=(tag,))

        # Enable or disable column scroll buttons
        if self.current_column_start > 0:
            self.left_button.config(state='normal')
        else:
            self.left_button.config(state='disabled')

        if end_col < len(all_columns):
            self.right_button.config(state='normal')
        else:
            self.right_button.config(state='disabled')

    def scroll_columns_left(self):
        if self.current_column_start > 0:
            self.current_column_start -= 1
            self.update_display()

    def scroll_columns_right(self):
        if self.df is None:
            return
        if self.current_column_start + self.max_columns < len(self.df.columns):
            self.current_column_start += 1
            self.update_display()

    def load_mysql_tables(self):
        # Prompt for MySQL connection details
        host = simpledialog.askstring("MySQL Host", "Enter MySQL host:", initialvalue="localhost")
        if host is None:
            return
        user = simpledialog.askstring("MySQL User", "Enter MySQL username:", initialvalue="root")
        if user is None:
            return
        password = simpledialog.askstring("MySQL Password", "Enter MySQL password:", show='*')
        if password is None:
            return
        database = simpledialog.askstring("MySQL Database", "Enter MySQL database name:")
        if database is None:
            return

        try:
            connection = mysql.connector.connect(
                host=host,
                user=user,
                password=password,
                database=database
            )
            if connection.is_connected():
                self.mysql_config = dict(host=host, user=user, password=password, database=database)
                cursor = connection.cursor()
                cursor.execute("SHOW TABLES")
                tables = cursor.fetchall()
                self.mysql_tables = [table[0] for table in tables]
                if self.mysql_tables:
                    self.mysql_combox['values'] = self.mysql_tables
                    self.mysql_combox.current(0)
                    self.mysql_combox.config(state='readonly')
                    messagebox.showinfo("نجاح", f"تم تحميل {len(self.mysql_tables)} جدول من قاعدة البيانات.")
                else:
                    messagebox.showinfo("معلومة", "لا توجد جداول في قاعدة البيانات.")
                cursor.close()
                connection.close()
        except Error as e:
            messagebox.showerror("خطأ في الاتصال بقاعدة البيانات", str(e))

    def on_mysql_table_selected(self, event=None):
        """بيجيب بيانات الجدول ويعرضها — والبحث بيشتغل عليها زي ملف Excel بالظبط."""
        selected_table = self.mysql_combox.get()
        if not selected_table or selected_table not in self.mysql_tables or not self.mysql_config:
            return
        connection = None
        try:
            connection = mysql.connector.connect(**self.mysql_config)
            cursor = connection.cursor()
            safe_name = selected_table.replace("`", "``")  # اسم الجدول جاي من SHOW TABLES
            cursor.execute(f"SELECT * FROM `{safe_name}` LIMIT {int(self.mysql_max_rows)}")
            rows = cursor.fetchall()
            columns = [d[0] for d in cursor.description]
            cursor.close()
            self.df = pd.DataFrame(rows, columns=self.clean_columns(columns))
            self.excel_file = None
            self.combox.set('')
            self.combox.config(state='disabled')
            self.current_column_start = 0
            self.search_bar.config(state='normal')
            self.search_bar.delete(0, tk.END)
            self.display_results(self.df)
            if len(rows) >= self.mysql_max_rows:
                messagebox.showinfo("معلومة", f"اتعرض أول {self.mysql_max_rows:,} صف بس من الجدول.")
        except Error as e:
            messagebox.showerror("خطأ في قراءة الجدول", str(e))
        finally:
            if connection is not None and connection.is_connected():
                connection.close()

if __name__ == "__main__":
    root = tk.Tk()
    app = SearchApp(root)
    root.mainloop()
