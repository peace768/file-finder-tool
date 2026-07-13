import os
import sys
import shutil
import platform
import threading
import pandas as pd
from pathlib import Path
from collections import defaultdict

try:
    import tkinter as tk
    from tkinter import ttk, scrolledtext, filedialog, messagebox
    GUI_AVAILABLE = True
except ImportError:
    GUI_AVAILABLE = False


def get_desktop_path():
    """自动获取当前系统的桌面路径"""
    system = platform.system()
    if system == "Windows":
        return os.path.join(os.path.expanduser("~"), "Desktop")
    elif system == "Darwin":
        return os.path.join(os.path.expanduser("~"), "Desktop")
    else:
        return os.path.join(os.path.expanduser("~"), "Desktop")


class FileFinderApp:
    """图形界面版本"""
    def __init__(self, root):
        self.root = root
        self.root.title("移动硬盘文件筛选工具")
        self.root.geometry("700x550")
        self.root.resizable(True, True)

        self.style = ttk.Style()
        self.style.configure("TButton", padding=6)

        self.excel_path = tk.StringVar()
        self.source_path = tk.StringVar()
        self.target_path = tk.StringVar()

        desktop = get_desktop_path()
        self.excel_path.set(os.path.join(desktop, "found.xlsx"))
        self.target_path.set(os.path.join(desktop, "筛选结果"))

        if platform.system() == "Windows":
            self.source_path.set("C:/")
        else:
            self.source_path.set("/Volumes/")

        self.build_ui()

    def build_ui(self):
        title = ttk.Label(self.root, text="📂 移动硬盘文件筛选工具",
                         font=("Arial", 16, "bold"))
        title.pack(pady=10)

        info = ttk.Label(self.root, text=f"系统: {platform.system()} | 桌面: {get_desktop_path()}")
        info.pack(pady=2)

        frame = ttk.Frame(self.root)
        frame.pack(padx=20, pady=10, fill="x")

        ttk.Label(frame, text="Excel 文件:").grid(row=0, column=0, sticky="w", pady=5)
        ttk.Entry(frame, textvariable=self.excel_path, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(frame, text="浏览", command=self.browse_excel).grid(row=0, column=2)

        ttk.Label(frame, text="搜索路径:").grid(row=1, column=0, sticky="w", pady=5)
        ttk.Entry(frame, textvariable=self.source_path, width=50).grid(row=1, column=1, padx=5)
        ttk.Button(frame, text="浏览", command=self.browse_source).grid(row=1, column=2)

        ttk.Label(frame, text="保存到:").grid(row=2, column=0, sticky="w", pady=5)
        ttk.Entry(frame, textvariable=self.target_path, width=50).grid(row=2, column=1, padx=5)
        ttk.Button(frame, text="浏览", command=self.browse_target).grid(row=2, column=2)

        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(pady=10)

        self.start_btn = ttk.Button(btn_frame, text="🚀 开始筛选", command=self.start_search,
                                   width=20)
        self.start_btn.pack(side="left", padx=5)

        ttk.Button(btn_frame, text="🛑 退出", command=self.root.quit,
                  width=15).pack(side="left", padx=5)

        self.progress = ttk.Progressbar(self.root, length=600, mode="determinate")
        self.progress.pack(pady=10)

        self.status_label = ttk.Label(self.root, text="就绪", font=("Arial", 10))
        self.status_label.pack(pady=2)

        log_frame = ttk.LabelFrame(self.root, text="运行日志")
        log_frame.pack(padx=20, pady=5, fill="both", expand=True)

        self.log_text = scrolledtext.ScrolledText(log_frame, height=15,
                                                     font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True, padx=5, pady=5)

        tip = ttk.Label(self.root, text="💡 匹配规则: Excel中的ID = 文件名(不含扩展名)",
                       foreground="gray")
        tip.pack(pady=5)

    def browse_excel(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.excel_path.set(path)

    def browse_source(self):
        path = filedialog.askdirectory()
        if path:
            self.source_path.set(path)

    def browse_target(self):
        path = filedialog.askdirectory()
        if path:
            self.target_path.set(path)

    def log(self, message):
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.root.update_idletasks()

    def start_search(self):
        self.start_btn.config(state="disabled")
        self.progress["value"] = 0
        self.log_text.delete(1.0, "end")

        thread = threading.Thread(target=self.run_search, daemon=True)
        thread.start()

    def run_search(self):
        try:
            excel_path = self.excel_path.get()
            source_drive = self.source_path.get()
            target_folder = self.target_path.get()

            self.log(f"📖 读取 Excel: {excel_path}")
            self.status_label.config(text="正在读取 Excel...")

            df = pd.read_excel(excel_path)
            column_name = df.columns[0]
            keywords = df[column_name].dropna().astype(str).tolist()

            self.log(f"✅ 找到 {len(keywords)} 个关键字")
            self.log(f"   前5个: {keywords[:5]}")

            target_path = Path(target_folder)
            target_path.mkdir(parents=True, exist_ok=True)
            self.log(f"📂 目标文件夹: {target_path}")

            self.status_label.config(text="正在索引文件...")
            self.log(f"\n🔎 正在遍历: {source_drive}")

            # 用【文件名(不含扩展名)】作为索引键
            file_index = defaultdict(list)
            source = Path(source_drive)

            if not source.exists():
                raise FileNotFoundError(f"源路径不存在: {source_drive}")

            file_count = 0
            folder_count = 0

            for root, dirs, files in os.walk(source):
                folder_count += 1
                for filename in files:
                    # ========== 用文件名(不含扩展名)作为键 ==========
                    stem = Path(filename).stem.lower()
                    file_index[stem].append(Path(root) / filename)
                    # =============================================
                    file_count += 1
                    if file_count % 10000 == 0:
                        self.log(f"   已索引 {file_count} 个文件...")
                        self.progress["value"] = min(file_count / 1000, 50)

            self.log(f"✅ 遍历完成: {folder_count} 个文件夹, {file_count} 个文件")
            self.progress["value"] = 50

            self.status_label.config(text="正在精确匹配和复制...")
            self.log(f"\n📂 开始【忽略扩展名的精确匹配】...")

            matched_count = 0
            not_found = []

            for idx, keyword in enumerate(keywords, 1):
                search_key = keyword.lower()

                # ========== 精确匹配：文件名(不含扩展名)完全一致 ==========
                if search_key in file_index:
                    found_files = file_index[search_key]
                else:
                    found_files = []
                # ======================================================

                progress = 50 + (idx / len(keywords)) * 50
                self.progress["value"] = progress
                self.status_label.config(text=f"处理中... {idx}/{len(keywords)}")

                if not found_files:
                    not_found.append(keyword)
                    self.log(f"  ❌ [{idx}/{len(keywords)}] 未找到: {keyword}")
                    continue

                for src_file in found_files:
                    dest_name = src_file.name
                    dest_file = target_path / dest_name

                    counter = 1
                    while dest_file.exists():
                        stem = src_file.stem
                        suffix = src_file.suffix
                        dest_name = f"{stem}_副本{counter}{suffix}"
                        dest_file = target_path / dest_name
                        counter += 1

                    try:
                        shutil.copy2(src_file, dest_file)
                        matched_count += 1
                        self.log(f"  ✅ [{idx}/{len(keywords)}] 已复制: {src_file.name}")
                        self.log(f"      来源: {src_file.parent}")
                    except Exception as e:
                        self.log(f"  ⚠️ 复制失败 {src_file.name}: {e}")

            if not_found:
                not_found_path = target_path / "未找到的文件.txt"
                with open(not_found_path, 'w', encoding='utf-8') as f:
                    f.write(f"共 {len(not_found)} 个关键字未找到:\n")
                    f.write("-" * 40 + "\n")
                    for name in not_found:
                        f.write(name + "\n")
                self.log(f"\n📄 未找到列表已保存: {not_found_path}")

            self.progress["value"] = 100
            self.status_label.config(text="✅ 完成！")
            self.log(f"\n{'='*50}")
            self.log(f"📊 总计: {len(keywords)} 个关键字")
            self.log(f"   成功复制: {matched_count} 个文件")
            self.log(f"   未找到: {len(not_found)} 个")
            self.log(f"   目标文件夹: {target_path.absolute()}")

            messagebox.showinfo("完成", f"筛选完成！\n成功复制: {matched_count} 个文件\n未找到: {len(not_found)} 个")

        except Exception as e:
            self.log(f"\n❌ 错误: {str(e)}")
            self.status_label.config(text="发生错误")
            messagebox.showerror("错误", str(e))
        finally:
            self.start_btn.config(state="normal")


def run_cli():
    """命令行版本"""
    desktop = get_desktop_path()
    print(f"💻 系统: {platform.system()}")
    print(f"📂 桌面: {desktop}")

    excel_path = input(f"Excel 文件路径 [{os.path.join(desktop, 'found.xlsx')}]: ").strip()
    if not excel_path:
        excel_path = os.path.join(desktop, "found.xlsx")

    default_source = "G:\\\\" if platform.system() == "Windows" else "/Volumes/"
    source_drive = input(f"搜索路径 [{default_source}]: ").strip()
    if not source_drive:
        source_drive = default_source

    target_folder = input(f"保存到 [{os.path.join(desktop, '筛选结果')}]: ").strip()
    if not target_folder:
        target_folder = os.path.join(desktop, "筛选结果")

    print(f"\n📖 读取 Excel: {excel_path}")
    df = pd.read_excel(excel_path)
    column_name = df.columns[0]
    keywords = df[column_name].dropna().astype(str).tolist()
    print(f"📋 共 {len(keywords)} 个关键字")

    target_path = Path(target_folder)
    target_path.mkdir(parents=True, exist_ok=True)

    print(f"\n🔎 正在遍历: {source_drive}")

    # 用【文件名(不含扩展名)】作为索引键
    file_index = defaultdict(list)
    source = Path(source_drive)

    if not source.exists():
        raise FileNotFoundError(f"源路径不存在: {source_drive}")

    file_count = 0
    for root, dirs, files in os.walk(source):
        for filename in files:
            stem = Path(filename).stem.lower()
            file_index[stem].append(Path(root) / filename)
            file_count += 1
            if file_count % 50000 == 0:
                print(f"   已索引 {file_count} 个文件...")

    print(f"✅ 遍历完成: {file_count} 个文件")

    matched_count = 0
    not_found = []

    print(f"\n📂 开始【忽略扩展名的精确匹配】...")

    for idx, keyword in enumerate(keywords, 1):
        search_key = keyword.lower()

        # ========== 精确匹配：文件名(不含扩展名)完全一致 ==========
        if search_key in file_index:
            found_files = file_index[search_key]
        else:
            found_files = []
        # ======================================================

        if not found_files:
            not_found.append(keyword)
            print(f"  ❌ [{idx}/{len(keywords)}] 未找到: {keyword}")
            continue

        for src_file in found_files:
            dest_name = src_file.name
            dest_file = target_path / dest_name

            counter = 1
            while dest_file.exists():
                stem = src_file.stem
                suffix = src_file.suffix
                dest_name = f"{stem}_副本{counter}{suffix}"
                dest_file = target_path / dest_name
                counter += 1

            try:
                shutil.copy2(src_file, dest_file)
                matched_count += 1
                print(f"  ✅ [{idx}/{len(keywords)}] 已复制: {src_file.name}")
            except Exception as e:
                print(f"  ⚠️ 复制失败: {e}")

    print(f"\n{'='*50}")
    print(f"📊 完成: {matched_count} 个成功, {len(not_found)} 个未找到")

    if not_found:
        not_found_path = target_path / "未找到的文件.txt"
        with open(not_found_path, 'w', encoding='utf-8') as f:
            for name in not_found:
                f.write(name + "\n")
        print(f"📄 未找到列表: {not_found_path}")


if __name__ == "__main__":
    if GUI_AVAILABLE:
        root = tk.Tk()
        app = FileFinderApp(root)
        root.mainloop()
    else:
        print("⚠️ 未检测到图形界面，使用命令行模式")
        run_cli()
