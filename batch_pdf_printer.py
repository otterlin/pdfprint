import os
import sys
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# 處理 PyInstaller 打包路徑
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

# 嘗試導入必要函式庫
HAS_PYWIN32 = False
try:
    import win32api
    import win32print
    import win32con
    HAS_PYWIN32 = True
except ImportError:
    HAS_PYWIN32 = False

class PDFPrinterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("批次 PDF 列印工具 (修復順序跳號版)")
        self.root.geometry("600x700")
        
        self.selected_files = []
        self.setup_ui()
        
        if HAS_PYWIN32:
            self.refresh_printers()
        else:
            messagebox.showerror("環境錯誤", "請安裝 pywin32 函式庫")

    def setup_ui(self):
        header = tk.Label(self.root, text="PDF 批次列印工具", font=("Microsoft JhengHei", 16, "bold"))
        header.pack(pady=10)

        # 檔案區域
        file_frame = tk.LabelFrame(self.root, text="檔案清單 (將按檔名排序)", padx=10, pady=10)
        file_frame.pack(fill="both", padx=20, pady=5, expand=True)
        
        btn_box = tk.Frame(file_frame)
        btn_box.pack(fill="x")
        tk.Button(btn_box, text="選擇 PDF 檔案", command=self.select_files).pack(side="left")
        tk.Button(btn_box, text="清除清單", command=self.clear_list).pack(side="right")

        self.file_listbox = tk.Listbox(file_frame, selectmode="multiple")
        self.file_listbox.pack(fill="both", pady=5, expand=True)

        # 設定區域
        settings_frame = tk.LabelFrame(self.root, text="列印與進階設定", padx=10, pady=10)
        settings_frame.pack(fill="x", padx=20, pady=5)

        # 印表機選擇
        tk.Label(settings_frame, text="選擇印表機:").grid(row=0, column=0, sticky="w")
        self.printer_combo = ttk.Combobox(settings_frame, state="readonly")
        self.printer_combo.grid(row=0, column=1, sticky="ew", padx=5)
        tk.Button(settings_frame, text="重新整理", command=self.refresh_printers).grid(row=0, column=2)

        # 雙面列印
        tk.Label(settings_frame, text="列印模式:").grid(row=1, column=0, sticky="nw", pady=5)
        self.duplex_var = tk.IntVar(value=1)
        mode_frame = tk.Frame(settings_frame)
        mode_frame.grid(row=1, column=1, sticky="w", pady=5)
        tk.Radiobutton(mode_frame, text="單面", variable=self.duplex_var, value=1).pack(side="left")
        tk.Radiobutton(mode_frame, text="雙面(長邊)", variable=self.duplex_var, value=2).pack(side="left")
        tk.Radiobutton(mode_frame, text="雙面(短邊)", variable=self.duplex_var, value=3).pack(side="left")

        # 列印間隔 (解決跳號核心)
        tk.Label(settings_frame, text="列印間隔(秒):").grid(row=2, column=0, sticky="w")
        self.delay_var = tk.DoubleVar(value=2.0)
        self.delay_spin = tk.Spinbox(settings_frame, from_=0.5, to=10.0, increment=0.5, textvariable=self.delay_var, width=10)
        self.delay_spin.grid(row=2, column=1, sticky="w", padx=5)
        tk.Label(settings_frame, text="* 增加間隔可防止順序錯亂", fg="gray", font=("", 8)).grid(row=2, column=1, sticky="e")

        settings_frame.columnconfigure(1, weight=1)

        # 列印按鈕
        self.print_btn = tk.Button(
            self.root, text="開始有序列印", command=self.start_printing,
            bg="#4CAF50", fg="white", font=("Microsoft JhengHei", 12, "bold"), height=2
        )
        self.print_btn.pack(fill="x", padx=20, pady=15)

        self.status_var = tk.StringVar(value="就緒")
        tk.Label(self.root, textvariable=self.status_var, bd=1, relief="sunken", anchor="w").pack(side="bottom", fill="x")

    def refresh_printers(self):
        try:
            printers = [p[2] for p in win32print.EnumPrinters(win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
            self.printer_combo['values'] = printers
            default = win32print.GetDefaultPrinter()
            if default in printers: self.printer_combo.set(default)
            elif printers: self.printer_combo.current(0)
        except Exception as e:
            messagebox.showerror("錯誤", f"無法讀取印表機: {e}")

    def select_files(self):
        files = list(filedialog.askopenfilenames(title="選擇 PDF", filetypes=[("PDF 檔案", "*.pdf")]))
        # 強制依據檔名排序
        files.sort()
        for f in files:
            if f not in self.selected_files:
                self.selected_files.append(f)
        
        # 重新整理顯示列表
        self.selected_files.sort()
        self.file_listbox.delete(0, tk.END)
        for f in self.selected_files:
            self.file_listbox.insert(tk.END, os.path.basename(f))

    def clear_list(self):
        self.selected_files = []
        self.file_listbox.delete(0, tk.END)

    def set_printer_duplex(self, printer_name, mode):
        hPrinter = win32print.OpenPrinter(printer_name, {"DesiredAccess": win32print.PRINTER_ALL_ACCESS})
        try:
            prop = win32print.GetPrinter(hPrinter, 2)
            devmode = prop['pDevMode']
            devmode.Duplex = mode
            win32print.SetPrinter(hPrinter, 2, prop, 0)
        finally:
            win32print.ClosePrinter(hPrinter)

    def start_printing(self):
        if not self.selected_files:
            messagebox.showwarning("警告", "請先選擇檔案")
            return
        
        printer_name = self.printer_combo.get()
        duplex_mode = self.duplex_var.get()
        delay_sec = self.delay_var.get()
        
        if not messagebox.askyesno("確認", f"將依序列印 {len(self.selected_files)} 個檔案，間隔 {delay_sec} 秒。確定嗎？"):
            return

        try:
            self.set_printer_duplex(printer_name, duplex_mode)
            win32print.SetDefaultPrinter(printer_name)
            
            # 確保檔案順序
            self.selected_files.sort()

            for i, file_path in enumerate(self.selected_files):
                fname = os.path.basename(file_path)
                self.status_var.set(f"正在列印 ({i+1}/{len(self.selected_files)}): {fname}")
                self.root.update()
                
                # 執行列印
                win32api.ShellExecute(0, "print", file_path, None, ".", 0)
                
                # 關鍵：如果是最後一個檔案就不需要等待
                if i < len(self.selected_files) - 1:
                    time.sleep(delay_sec)
            
            messagebox.showinfo("成功", "所有任務已發送，請檢查印表機。")
            self.status_var.set("列印完成")
        except Exception as e:
            messagebox.showerror("失敗", f"發生錯誤: {e}")

if __name__ == "__main__":
    root = tk.Tk()
    app = PDFPrinterApp(root)
    root.mainloop()
