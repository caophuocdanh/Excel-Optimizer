import tkinter as tk
from tkinter import filedialog, messagebox
import os, zipfile, tempfile, shutil, re, threading, queue, random, ctypes, sys
from concurrent.futures import ThreadPoolExecutor

def resource_path(relative_path):
    """ Lấy đường dẫn tuyệt đối đến tài nguyên, hỗ trợ cả khi chạy script và khi đã build exe """
    try:
        # PyInstaller tạo thư mục tạm và lưu đường dẫn trong _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class ExcelOptimizer:
    def __init__(self, root):
        self.root = root
        self.root.title("EXCEL OPTIMIZER by DanhIT")
        self.root.geometry("500x350")
        self.root.configure(bg="#FFFFFF")

        # --- NẠP ICON AN TOÀN ---
        try:
            icon_p = resource_path("icon.ico")
            self.root.iconbitmap(icon_p)
        except:
            pass

        self.files = []
        self.queue = queue.Queue()
        self.is_running = False

        self.setup_ui()
        self.root.after(100, self.process_queue)

    def setup_ui(self):
        # --- HEADER ---
        header = tk.Frame(self.root, bg="#000000", pady=5)
        header.pack(fill="x")
        tk.Label(header, text="EXCEL OPTIMIZER", font=("Arial", 7, "bold"), fg="#FFFFFF", bg="#000000").pack()

        # --- TOOLBAR ---
        toolbar = tk.Frame(self.root, bg="#FFFFFF", pady=15)
        toolbar.pack(fill="x", padx=20)

        btn_style = {
            "font": ("Arial", 8, "bold"), "bg": "#FFFFFF", "fg": "#000000",
            "activebackground": "#000000", "activeforeground": "#FFFFFF",
            "relief": "solid", "bd": 1, "padx": 20, "pady": 5, "cursor": "hand2"
        }

        tk.Button(toolbar, text="ADD FILES", command=self.add_files, **btn_style).pack(side="left", padx=2)
        tk.Button(toolbar, text="CLEAR", command=self.clear, **btn_style).pack(side="left", padx=2)
        
        self.btn_run = tk.Button(toolbar, text="RUN PROCESS", command=self.start, **btn_style)
        self.btn_run.config(bg="#000000", fg="#FFFFFF")
        self.btn_run.pack(side="right", padx=2)

        # --- FILE QUEUE ---
        main = tk.Frame(self.root, bg="#FFFFFF")
        main.pack(fill="both", expand=True, padx=20)
        
        self.listbox = tk.Listbox(
            main, font=("Consolas", 9), bd=1, relief="solid", 
            highlightthickness=0, selectbackground="#000000"
        )
        self.listbox.pack(fill="both", expand=True)

        # --- FOOTER ---
        footer = tk.Frame(self.root, bg="#FFFFFF", pady=10)
        footer.pack(fill="x", padx=20)

        self.funny_label = tk.Label(footer, text="", font=("Arial", 8, "italic bold"), bg="#FFFFFF")
        self.funny_label.pack(side="left")

        self.status_var = tk.StringVar(value="READY")
        tk.Label(footer, textvariable=self.status_var, font=("Arial", 7, "bold"), bg="#FFFFFF", fg="#BBBBBB").pack(side="right")

        p_bg = tk.Frame(self.root, bg="#EEEEEE", height=2)
        p_bg.pack(fill="x", side="bottom")
        p_bg.pack_propagate(False)
        self.progress_fg = tk.Frame(p_bg, bg="#000000", width=0)
        self.progress_fg.pack(side="left", fill="y")

    def animate_text(self):
        if self.is_running:
            colors = ["#000000", "#666666", "#999999", "#CCCCCC"]
            self.funny_label.config(fg=random.choice(colors))
            self.root.after(120, self.animate_text)
        else: 
            self.funny_label.config(fg="#FFFFFF")

    def set_progress(self, percent):
        self.root.update_idletasks()
        w = self.progress_fg.master.winfo_width()
        self.progress_fg.config(width=int(w * (percent / 100)))

    def add_files(self):
        files = filedialog.askopenfilenames(filetypes=[("Excel files", "*.xlsx")])
        for f in files:
            if f not in self.files:
                self.files.append(f)
                self.listbox.insert(tk.END, f" [ WAIT ]   {os.path.basename(f)}")
        self.status_var.set(f"TOTAL: {len(self.files)}")

    def clear(self):
        if self.is_running: return
        self.files = []
        self.listbox.delete(0, tk.END)
        self.set_progress(0)
        self.funny_label.config(text="")
        self.status_var.set("READY")

    def start(self):
        if not self.files or self.is_running: return
        self.is_running = True
        self.funny_label.config(text="Buồn buồn ngồi code app chơi, ai ngờ code chạy mừng ơi là mừng.")
        self.animate_text()
        threading.Thread(target=self.run, daemon=True).start()

    def run(self):
        total = len(self.files)
        with ThreadPoolExecutor(max_workers=4) as executor:
            for index, file in enumerate(self.files):
                executor.submit(self.process_file, file, index, total)

    def process_file(self, file, index, total):
        fn = os.path.basename(file)
        try:
            self.queue.put(("update_list", index, f" [ .... ]   {fn} (Processing...)"))
            temp_dir = tempfile.mkdtemp()
            with zipfile.ZipFile(file, "r") as zr: 
                zr.extractall(temp_dir)
            
            sheet_dir = os.path.join(temp_dir, "xl", "worksheets")
            if os.path.exists(sheet_dir):
                for sheet in os.listdir(sheet_dir):
                    if sheet.endswith(".xml"):
                        p = os.path.join(sheet_dir, sheet)
                        with open(p, "r", encoding="utf-8") as f: 
                            content = f.read()
                        content = re.sub(r'<row r="\d+" s="1" customFormat="1"\s*/>', "", content)
                        content = re.sub(r'<row r="\d+" spans="[^"]*">(?:<c[^>]+/>)+</row>', "", content)
                        with open(p, "w", encoding="utf-8") as f: 
                            f.write(content)

            new_file = file.replace(".xlsx", "_optimized.xlsx")
            with zipfile.ZipFile(new_file, "w", zipfile.ZIP_DEFLATED) as zf:
                for r, _, fns in os.walk(temp_dir):
                    for f2 in fns:
                        fp = os.path.join(r, f2)
                        zf.write(fp, os.path.relpath(fp, temp_dir))
            
            shutil.rmtree(temp_dir)
            self.queue.put(("update_list", index, f" [ DONE ]   {fn}"))
            
        except Exception:
            self.queue.put(("update_list", index, f" [ ERR! ]   {fn}"))
        finally:
            self.queue.put(("progress", (index + 1) / total * 100))

    def process_queue(self):
        while not self.queue.empty():
            msg = self.queue.get()
            if msg[0] == "update_list":
                self.listbox.delete(msg[1])
                self.listbox.insert(msg[1], msg[2])
            elif msg[0] == "progress":
                self.set_progress(msg[1])
                if msg[1] >= 100:
                    self.is_running = False
                    self.status_var.set("ALL COMPLETED")
        self.root.after(100, self.process_queue)

if __name__ == "__main__":
    try:
        myappid = 'danhit.exceloptimizer.v1'
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
    except:
        pass

    root = tk.Tk()
    app = ExcelOptimizer(root)
    root.mainloop()