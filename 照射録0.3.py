import os
import tkinter as tk
from tkinter import messagebox,filedialog,simpledialog
import threading
import pandas as pd
from tkcalendar import Calendar 
from datetime import datetime
import tkinter.ttk as ttk
from datetimejp import JDate
import sqlite3
from tkinter import filedialog, messagebox, Menu
import re
import uuid
import win32com.client


from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
import textwrap




# 医者の情報の定義
DOCTORS = ["朝倉", "野上", "鶴薗", "田辺","管理者"]


# 初期値用のグローバル変数
initial_database_path = ""
initial_output_folder_path = ""



#ログインウィンドウ
class LoginWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("照射録")
        self.geometry("320x120")        
        self.logged_in_doctor = None        
        self.logout_timer = None
        self.logout_time = 300  # 初期値5分 (300秒)
        self.db_file = ""
        
        
        # ウィンドウを中央に配置
        self.update_idletasks()
        self.tk.call('tk::PlaceWindow', self._w, 'center')
        
        
        # ログの読み込み
        self.load_logs()

        # 初期値設定
        self.create_widgets()
        self.create_menu_bar()
    #メニューバー
    def create_menu_bar(self):
        menu_bar = tk.Menu(self) 
        # 設定メニューの作成
        settings_menu = tk.Menu(menu_bar, tearoff=0)

        # データベースの指定サブメニュー
        database_menu = tk.Menu(settings_menu, tearoff=0)
        
        # データベースパスの変数
        self.database_path_var = tk.StringVar(value=initial_database_path)
        
        
        # ファイルメニューの作成
        file_menu = tk.Menu(menu_bar, tearoff=0)
        menu_bar.add_cascade(label="ファイル", menu=file_menu)

        # 一覧メニュー項目の追加
        file_menu.add_command(label="一覧", command=lambda: DatabaseViewer(self.db_file))

        """"
        # フォルダメニューの作成
        folder_menu = tk.Menu(menu_bar, tearoff=0)
        menu_bar.add_cascade(label="フォルダ", menu=folder_menu)
        
        # PDFフォルダを開くメニュー項目の追加
        folder_menu.add_command(label="PDFフォルダを開く", command=self.open_pdf_folder)
          
                
        # 出力メニュー
        output_menu = Menu(menu_bar, tearoff=0)
        output_menu.add_command(label="出力")
        menu_bar.add_cascade(label="出力", menu=output_menu)
        """
                
        #設定メニュー
        menu_bar.add_cascade(label="設定", menu=settings_menu)
        
        # データベースパスの表示と指定の追加
        database_menu.add_command(label=f"データベースパス: {self.db_file}", command=lambda: messagebox.showinfo("データベースパス", self.database_path_var.get()))
        database_menu.add_command(label="データベースを指定", command=self.browse_database)
        settings_menu.add_cascade(label="データベースの設定", menu=database_menu)

        # 出力フォルダの指定サブメニュー
        output_folder_menu = tk.Menu(settings_menu, tearoff=0)
        
        # 出力フォルダパスの変数
        self.output_folder_path_var = tk.StringVar(value=initial_output_folder_path)
        
        
        # 出力フォルダパスの表示と指定の追加
        output_folder_menu = tk.Menu(settings_menu, tearoff=0)
        self.output_folder_path_var = tk.StringVar(value=initial_output_folder_path)
        output_folder_menu.add_command(label=f"出力フォルダパス: {initial_output_folder_path}", command=lambda: messagebox.showinfo("出力フォルダパス", self.output_folder_path_var.get()))
        output_folder_menu.add_command(label="出力フォルダを指定", command=self.browse_output_folder)
        settings_menu.add_cascade(label="出力フォルダの設定", menu=output_folder_menu)

                
        
        
        # ログアウト時間設定サブメニュー
        logout_time_menu = tk.Menu(settings_menu, tearoff=0)
        logout_time_menu.add_command(label=f"現在の設定時間: {self.logout_time // 60} 分", command=lambda: messagebox.showinfo("現在の設定時間", f"{self.logout_time // 60} 分"))
        logout_time_menu.add_command(label="時間を設定", command=self.set_logout_time)
        settings_menu.add_cascade(label="ログアウト時間の設定", menu=logout_time_menu)
        
        # メニューバーのセット
        self.config(menu=menu_bar)
    
   
    # PDFフォルダを開くmenu
    def open_pdf_folder(self):
        if initial_output_folder_path:
            if os.path.exists(initial_output_folder_path):
                os.startfile(initial_output_folder_path)
            else:
                messagebox.showerror("エラー", "指定されたフォルダが存在しません。")
        else:
            messagebox.showwarning("警告", "PDFフォルダのパスが設定されていません。")
        
    #出力フォルダ設定ログ
    def browse_output_folder(self):
        global initial_output_folder_path
        initial_output_folder_path = filedialog.askdirectory()
        self.create_menu_bar()
        self.save_logs()
    
    #ウィジェット配置
    def create_widgets(self):
        self.doctor_name_label = tk.Label(self, text="ユーザー名:")
        self.doctor_name_label.grid(row=0, column=0, padx=10, pady=5, sticky="w")
        
        self.doctor_name_var = tk.StringVar(self)
        self.doctor_name_dropdown = tk.OptionMenu(self, self.doctor_name_var, *DOCTORS)
        self.doctor_name_dropdown.grid(row=0, column=1, padx=10, pady=5, sticky="w")

        self.login_button = tk.Button(self, text="ログイン", command=self.doctor_login)
        self.login_button.grid(row=0, column=2, padx=10, pady=10)
        
        
        self.selection_var = tk.StringVar(value="オーダー発行")
        self.patient_info_radio = tk.Radiobutton(self, text="オーダー発行", variable=self.selection_var, value="オーダー発行")
        self.patient_info_radio.grid(row=1, column=0, padx=10, pady=5, sticky="w")
        
        self.register_patient_radio = tk.Radiobutton(self, text="新規登録・更新", variable=self.selection_var, value="新規登録・更新")
        self.register_patient_radio.grid(row=1, column=1, padx=10, pady=5, sticky="w")

        self.open_button = tk.Button(self, text="開く", command=self.open_selected_window)
        self.open_button.grid(row=1, column=2, padx=10, pady=10)
    #ログイン+バーにログイン情報を表示
    def doctor_login(self):
        doctor_name = self.doctor_name_var.get()
        

        if doctor_name in DOCTORS:  
            messagebox.showinfo("ログイン成功", "ログインに成功しました。")
            self.logged_in_doctor = doctor_name  # ログインしたユーザー名を保持
            self.title(f"照射録 -- ログイン: {self.logged_in_doctor}")
            self.login_button.config(text="ログアウト", command=self.doctor_logout)            
            self.reset_logout_timer()  # タイマーをリセット            
        else:
            messagebox.showerror("エラー", "ユーザー名またはパスワードが間違っています。")
    
    # ログアウト
    def doctor_logout(self):
        self.logged_in_doctor = None
        self.title("照射録")
        self.login_button.config(text="ログイン", command=self.doctor_login)
        messagebox.showinfo("ログアウト", "ログアウトしました。")
        if self.logout_timer is not None:
            self.logout_timer.cancel()

    # 自動ログアウトタイマーのリセットと開始
    def reset_logout_timer(self):
        if self.logout_timer is not None:
            self.logout_timer.cancel()
        self.logout_timer = threading.Timer(self.logout_time, self.doctor_logout)
        self.logout_timer.start()

    # ログアウトタイムの設定
    def set_logout_time(self):
        time_input = simpledialog.askinteger("ログアウト時間設定", "ログアウトまでの時間を分単位で入力してください:", minvalue=1, maxvalue=60)
        if time_input:
            self.logout_time = time_input * 60  # 分を秒に変換
            self.save_logs()  # 新しいログアウト時間を保存
            self.create_menu_bar()  # メニューバーを再描画
    
    #UUID（検査ID）の発行
    def generate_uuid(self):
       return str(uuid.uuid4())
             
    
    # 選択したウィンドウを開く
    def open_selected_window(self):
        if not self.logged_in_doctor:
            messagebox.showerror("エラー", "先にログインしてください。")
            return

        if self.selection_var.get() == "オーダー発行":
            if not hasattr(self, 'patient_info_window') or not self.patient_info_window.winfo_exists():
                uuid = self.generate_uuid()  # UUIDを生成
                self.patient_info_window = PatientInfoWindow(self, self.logged_in_doctor, self.db_file, uuid)
                self.withdraw()  # ログインウィンドウを隠す
            else:
                self.patient_info_window.deiconify()
        elif self.selection_var.get() == "新規登録・更新":
            if not hasattr(self, 'register_patient_window') or not self.register_patient_window.winfo_exists():
                self.register_patient_window = RegisterPatientWindow(self, self.logged_in_doctor, self.db_file)
                self.withdraw()  # ログインウィンドウを隠す
        
            else:
                self.register_patient_window.deiconify()
            
    # データベース設定ログ
    def browse_database(self):
        db_file = filedialog.askopenfilename(filetypes=[("Database files", "*.db;*.sqlite3")])
        if db_file:
            self.db_file = db_file
            self.create_menu_bar()
            self.save_logs()
    
    # ログの保存
    def save_logs(self):
        with open("log.txt", "w", encoding="utf-8") as f:
            f.write(f"DatabasePath={self.db_file}\n")
            f.write(f"OutputFolderPath={initial_output_folder_path}\n")
            f.write(f"LogoutTime={self.logout_time}\n")
    
    # ログの読み込み
    def load_logs(self):
        global initial_output_folder_path
        try:
            with open("log.txt", "r", encoding="utf-8-sig") as f:
                for line in f:
                    key, value = line.strip().split("=")
                    if key == "DatabasePath":
                        self.db_file = value
                    elif key == "OutputFolderPath":
                        initial_output_folder_path = value
                    elif key == "LogoutTime":
                        self.logout_time = int(value)
                    
        except FileNotFoundError:
            print("ログファイルが見つかりません。初期値は設定されません。")
        except Exception as e:
            print(f"ログファイルの読み込み中にエラーが発生しました: {str(e)}")

    # ログの保存
    def save_logs(self):
        global initial_output_folder_path
        with open("log.txt", "w", encoding="utf-8") as f:
            f.write(f"DatabasePath={self.db_file}\n")
            f.write(f"OutputFolderPath={initial_output_folder_path}\n")
            f.write(f"LogoutTime={self.logout_time}\n")

    # ログインウィンドウを表示する
    def show_window(self):        
         self.deiconify()
    

# オーダー発行ウィンドウ
class PatientInfoWindow(tk.Toplevel):
    def __init__(self,parent, logged_in_doctor,db_file, uuid):
        super().__init__(parent)
        # ウィンドウの設定
        self.title("検査指示-- ログイン: " + logged_in_doctor)
        self.geometry("1100x650")        
        self.parent = parent        # ログインした医師の名前を保存
        self.logged_in_doctor = logged_in_doctor
        self.db_file = db_file
        self.uuid = uuid
        
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        
        
        
        # インスタンス変数の初期化
        self.patient_info = {}
        self.table_data = []
        
        # 左側のフレームを作成
        left_frame = tk.Frame(self, bd=0.5,relief="ridge")
        left_frame.grid(row=0, column=0, padx=10, pady=5,sticky="nsew")
        left_frame.grid_propagate(False)
        left_frame.config(width=500, height=600)

        # 右側のフレームを作成
        right_frame = tk.Frame(self, bd=0.5,relief="ridge")
        right_frame.grid(row=0, column=1, padx=10, pady=5,sticky="nsew")
        right_frame.grid_propagate(False)
        right_frame.config(width=500, height=600)

        # 左側のフレームにウィジェットを配置
        
        self.button_get_info = tk.Button(left_frame, text="情報取得", command=self.get_patient_info)
        self.button_get_info.grid(row=0, column=1, padx=130, pady=5, sticky="w")
        
        self.label_patient_id = tk.Label(left_frame, text="患者ID:")
        self.label_patient_id.grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.entry_patient_id = tk.Entry(left_frame,width=15)
        self.entry_patient_id.grid(row=0, column=1, padx=10, pady=5, sticky="w")
        self.entry_patient_id.focus_force()  # エントリに初期フォーカスを強制設定
        
        self.label_patient_name = tk.Label(left_frame, text="患者氏名:")
        self.label_patient_name.grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.patient_name_entry = tk.Entry(left_frame,width=15)
        self.patient_name_entry.grid(row=1, column=1, padx=10, pady=5, sticky="w")
        
        
        self.label_birthday = tk.Label(left_frame, text="生年月日:")
        self.label_birthday.grid(row=2, column=0, padx=10, pady=5, sticky="w")
        self.birthday_entry = tk.Entry(left_frame,width=30)
        self.birthday_entry.grid(row=2, column=1, padx=10, pady=5, sticky="w")

        self.label_age = tk.Label(left_frame, text="年齢:")
        self.label_age.grid(row=3, column=0, padx=10, pady=5, sticky="w")
        self.age_entry = tk.Entry(left_frame,width=5)
        self.age_entry.grid(row=3, column=1, padx=10, pady=5, sticky="w")

        self.label_gender = tk.Label(left_frame, text="性別:")
        self.label_gender.grid(row=4, column=0, padx=10, pady=5, sticky="w")
        self.gender_entry = tk.Entry(left_frame,width=5)
        self.gender_entry.grid(row=4, column=1, padx=10, pady=5, sticky="w")

        self.label_ward = tk.Label(left_frame, text="病棟:")
        self.label_ward.grid(row=5, column=0, padx=10, pady=5, sticky="w")
        self.ward_entry = tk.Entry(left_frame,width=5)
        self.ward_entry.grid(row=5, column=1, padx=10, pady=5, sticky="w")

        self.label_doctor_name = tk.Label(left_frame, text="依頼医:")
        self.label_doctor_name.grid(row=6, column=0, padx=10, pady=5, sticky="w")
        self.doctor_name_val = tk.Label(left_frame,text=logged_in_doctor)
        self.doctor_name_val.grid(row=6, column=1, padx=10, pady=5, sticky="w")

        
        # 検査日ラベルとエントリ
        self.label_inspection_date = ttk.Label(left_frame, text="検査日:")
        self.label_inspection_date.grid(row=7, column=0, padx=10, pady=5, sticky="w")

        self.entry_inspection_date = ttk.Entry(left_frame, width=20)
        self.entry_inspection_date.grid(row=7, column=1, padx=10, pady=5, sticky="w")
        
        # カレンダーの初期化とイベントバインディング
        self.cal = Calendar(left_frame, selectmode="day", date_pattern="yyyy-mm-dd", showweeknumbers=False)
        self.cal.grid(row=8, column=1, padx=0, pady=5, sticky="e")
        self.cal.bind("<<CalendarSelected>>", self.set_inspection_date)
        
        
        
        self.label_diagnosis_purpose = tk.Label(left_frame, text="検査目的:")
        self.label_diagnosis_purpose.grid(row=10, column=0, padx=10, pady=5, sticky="w")
        self.entry_diagnosis_purpose = tk.Text(left_frame, width=50, height=7)
        self.entry_diagnosis_purpose.grid(row=10, column=1, padx=10, pady=5, sticky="w")

   
                
        # ウィンドウ全体のグリッド配置を調整
        self.grid_columnconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
               
        # 検査選択のラベル
        self.label_test_type = tk.Label(right_frame, text="検査選択:")
        self.label_test_type.grid(row=0, column=0, padx=10, pady=5, sticky="w")

        # 検査項目の選択プルダウンメニュー
        self.test_type_var = tk.StringVar()
        self.test_type_dropdown = ttk.Combobox(right_frame, textvariable=self.test_type_var, values=["一般撮影", "ポータブル撮影", "腹部エコー", "心エコー", "その他エコー"])
        self.test_type_dropdown.grid(row=0, column=0, padx=80, pady=5, sticky="w")
        
        # 更新ボタン
        self.button_output = tk.Button(right_frame, text="更新", command=self.output_comments)
        self.button_output.grid(row=0, column=1, padx=0, pady=5, sticky="w")
        
        # プルダウンメニューの値が変更されたときにupdate_test_fieldsメソッドを呼び出す
        self.test_type_dropdown.bind("<<ComboboxSelected>>", self.update_test_fields) 

        # 検査の詳細を表示するフレーム
        self.test_details_frame = tk.Frame(right_frame)
        self.test_details_frame.grid(row=2, column=0, columnspan=6, padx=20, pady=5)
                        
        # テキストボックス
        self.label_comments = tk.Label(right_frame)
        self.label_comments.grid(row=10, column=0, padx=10, pady=5, sticky="w")
        self.entry_comments = tk.Text(right_frame, width=40, height=10)
        self.entry_comments.grid(row=10, column=0, padx=10, pady=5)
        
        # Clearボタン
        self.button_clear = tk.Button(right_frame, text="クリア", command=self.clear_comments)
        self.button_clear.grid(row=10, column=1, padx=0, pady=5)    
        
                
        #検査指示リストの作成    
        # 検査指示リストのTreeviewウィジェットを作成
        columns = ("撮影項目" ,"撮影条件（機器）")
        self.treeview = ttk.Treeview(right_frame, columns=columns, show='headings')

        # 列の設定
        self.treeview.heading("撮影項目", text="撮影項目")
        self.treeview.heading("撮影条件（機器）", text="撮影条件（機器）")
                

        # 列の幅を設定
        self.treeview.column("撮影項目", width=60)        
        self.treeview.column("撮影条件（機器）", width=100)
        

        # Treeviewウィジェットのスクロールバーを作成
        scrollbar = ttk.Scrollbar(right_frame, orient=tk.VERTICAL, command=self.treeview.yview)
        self.treeview.configure(yscroll=scrollbar.set)

        # Treeviewウィジェットとスクロールバーをパック
        self.treeview.grid(row=11, column=0, padx=10, pady=5, sticky="nsew")
        scrollbar.grid(row=11, column=1, sticky='ns')
        
        
        # PDF生成ボタン
        self.button_generate_pdf = tk.Button(right_frame, text="PDF生成", command=self.on_generate_pdf_button_click)
        self.button_generate_pdf.grid(row=15, column=1, padx=0, pady=5)

              
        # ノートブックを作成
        self.notebook = ttk.Notebook(self)
        self.notebook.grid(row=1, column=0, sticky="nsew")  
        
        
        # 撮影条件を定義したリスト
        self.conditions_list = [
            {"撮影項目": "胸部:立位（座位）", "撮影条件": "100kV, 160mA, 0.012sec, 半切"},
            {"撮影項目": "胸部:臥位", "撮影条件": "100kV, 160mA, 0.012sec, 半切"},
            {"撮影項目": "腹部:立位（座位）", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "腹部:臥位", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "腹部:KUB", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "腹部造影:座位", "撮影条件": "70kV, 200mA, 0.063sec, 半切,ガストログラフィン20ml"},
            {"撮影項目": "腹部造影:臥位", "撮影条件": "70kV, 200mA, 0.063sec, 半切,ガストログラフィン20ml"},
            {"撮影項目": "頭部2R", "撮影条件": "70kV, 200mA, 0.08sec, 四切"},
            {"撮影項目": "頸椎2R", "撮影条件": "70kV, 200mA, 0.04sec, 四切"},
            {"撮影項目": "胸椎2R", "撮影条件": "80kV, 250mA, 0.071sec, 大四"},
            {"撮影項目": "腰椎2R", "撮影条件": "75kV, 200mA, 0.063sec, 大四"},
            {"撮影項目": "肩関節2R:右", "撮影条件": "67kV, 200mA, 0.04sec, 四切"},
            {"撮影項目": "肩関節2R:左", "撮影条件": "67kV, 200mA, 0.04sec, 四切"},
            {"撮影項目": "肘関節2R:右", "撮影条件": "50kV, 100mA, 0.025sec, 大四"},
            {"撮影項目": "肘関節2R:左", "撮影条件": "50kV, 100mA, 0.025sec, 大四"},
            {"撮影項目": "手関節2R:右", "撮影条件": "45kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "手関節2R:左", "撮影条件": "45kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "上腕2R:右", "撮影条件": "67kV, 200mA, 0.04sec, 大四"},
            {"撮影項目": "上腕2R:左", "撮影条件": "67kV, 200mA, 0.04sec, 大四"},
            {"撮影項目": "前腕2R:右", "撮影条件": "50kV, 100mA, 0.025sec, 大四"},
            {"撮影項目": "前腕2R:左", "撮影条件": "50kV, 100mA, 0.025sec, 大四"},
            {"撮影項目": "手指2R:右", "撮影条件": "45kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "手指2R:左", "撮影条件": "45kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "股関節2R:右", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "股関節2R:左", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "膝関節2R:右", "撮影条件": "60kV, 100mA, 0.05sec, 四切"},
            {"撮影項目": "膝関節2R:左", "撮影条件": "60kV, 100mA, 0.05sec, 四切"},
            {"撮影項目": "足関節2R:右", "撮影条件": "50kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "足関節2R:左", "撮影条件": "50kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "大腿骨2R:右", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "大腿骨2R:左", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "下腿骨2R:右", "撮影条件": "60kV, 100mA, 0.05sec, 半切"},
            {"撮影項目": "下腿骨2R:左", "撮影条件": "60kV, 100mA, 0.05sec, 半切"},
            {"撮影項目": "足趾2R:右", "撮影条件": "50kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "足趾2R:左", "撮影条件": "50kV, 100mA, 0.025sec, 四切"},
            {"撮影項目": "肋骨2R", "撮影条件": "90kV, 160mA, 0.01sec, 半切"},
            {"撮影項目": "骨盤2R", "撮影条件": "70kV, 200mA, 0.063sec, 半切"},
            {"撮影項目": "胸部（座位）", "撮影条件": "60kV, 2mAs, 半切"},
            {"撮影項目": "胸部（臥位）", "撮影条件": "60kV, 2mAs, 半切"},
            {"撮影項目": "腹部（座位）", "撮影条件": "70kV, 8mAs, 半切"},
            {"撮影項目": "腹部（臥位）", "撮影条件": "70kV, 8mAs, 半切"},
            {"撮影項目": "腹部エコー","撮影条件": "SONIMAGE613"},
            {"撮影項目": "心エコー","撮影条件": "SONIMAGE613"},
            {"撮影項目": "その他エコー","撮影条件": "SONIMAGE613"} 
                       
        ]  
        
      
    #レフトフレーム内の情報    
    # 検査日を取得するメソッド
    def set_inspection_date(self, event):
        try:
            selected_date = self.cal.get_date()
            date_obj = datetime.strptime(selected_date, "%Y-%m-%d")
            weekdays = ["月", "火", "水", "木", "金", "土", "日"]
            weekday_str = weekdays[date_obj.weekday()]
            formatted_date = f"{selected_date}（{weekday_str}）"
            self.entry_inspection_date.delete(0, tk.END)
            self.entry_inspection_date.insert(tk.END, formatted_date)
        except Exception as e:
            print(f"Error in set_inspection_date: {e}")  # エラーがあれば表示
    # 入力したIDの患者情報取得
    def get_patient_info(self):
        
        # SQLiteデータベースからデータを取得
        try:
            conn = sqlite3.connect(self.db_file)
            self.cursor = conn.cursor()
            # patientsテーブルからデータを取得
            self.df = pd.read_sql_query("SELECT * FROM patients", conn)
            conn.close()
            
        except sqlite3.Error as e:
            messagebox.showerror("エラー", f"SQLiteデータベースの接続またはクエリ実行中にエラーが発生しました: {e}")
        
        #入力IDとデータベースの照合
        patient_id = self.entry_patient_id.get()
        if not patient_id:
            messagebox.showinfo("エラー", "IDが入力されていません。")
            return

        try:
            patient_id = int(patient_id)
        except ValueError:
            messagebox.showinfo("エラー", "IDは整数で入力してください。")
            return

        matching_rows = self.df[self.df['ID'] == patient_id]

        if not matching_rows.empty:
            patient_info = matching_rows[['ID', 'シメイ', '生年月日',  '性別', '病棟']].iloc[0].to_dict()
            self.display_patient_info(patient_info)

            
        else:
            messagebox.showinfo("エラー", "該当する番号が見つかりませんでした。")
    
    
    # 患者情報を表示するメソッド(和暦/西暦表示)
    def display_patient_info(self, patient_info):
        # 生年月日のTimestampオブジェクトを文字列に変換
        birthdate_str = str(patient_info['生年月日']).split()[0]        
        # 和暦の年月日を取得
        japanese_birthdate = self.get_japanese_birthdate(birthdate_str)   
        # 西暦の年月日を取得して表示形式に変換
        western_birthdate = self.get_western_birthdate(birthdate_str)
        # 和暦と西暦の年月日を組み合わせて表示
        display_birthdate = f"{japanese_birthdate}（{western_birthdate}）"
    
        # 年齢計算
        birthdate = datetime.strptime(birthdate_str, "%Y-%m-%d")
        today = datetime.today()
        age = today.year - birthdate.year - ((today.month, today.day) < (birthdate.month, birthdate.day))

        ward_str = str(int(patient_info['病棟'])) + "F"

        # 患者情報の表示
        self.patient_name_entry.delete(0, tk.END)
        self.patient_name_entry.insert(0, patient_info['シメイ'])

        self.birthday_entry.delete(0, tk.END)
        self.birthday_entry.insert(0, display_birthdate)
        
        self.age_entry.delete(0, tk.END)
        self.age_entry.insert(0, str(age))

        
        self.gender_entry.delete(0, tk.END)
        self.gender_entry.insert(0, patient_info['性別'])

        self.ward_entry.delete(0, tk.END)
        self.ward_entry.insert(0, ward_str)

    #和暦の取得
    def get_japanese_birthdate(self, birthdate_str):
        # 生年月日から和暦の年月日を取得
        jdate = JDate.strptime(birthdate_str, '%Y-%m-%d')    
        # 和暦の年を取得
        japanese_year = jdate.strftime('%g%e')
        # 和暦の年月日を文字列に整形
        japanese_birthdate_str = f"{japanese_year}年{jdate.month}月{jdate.day}日"
        return japanese_birthdate_str
    #西暦の取得
    def get_western_birthdate(self, birthdate_str):
        # 生年月日から西暦の年月日を取得して表示形式に変換
        birthdate_str = birthdate_str.split()[0]
        western_year = birthdate_str[:4]
        western_month = birthdate_str[5:7]
        western_day = birthdate_str[8:10]
        display_birthdate = f"{western_year}-{western_month}-{western_day}"
        return display_birthdate
    
     
    # ライトフレーム内の情報
    #検査選択、項目選択の出力　（output_to_treeviewtoとoutput_to_table_dataをトリガー）
    def output_comments(right_frame):
        test_type = right_frame.test_type_var.get()
        comments = right_frame.entry_comments.get("1.0", tk.END).strip()
        
        # 検査名を撮影項目に追加
        selected_fields = [test_type]
        
        output_text = f"{test_type}"
    
        selected_fields = []

        if test_type == "ポータブル撮影":
            if right_frame.portable_chest_seated.get():
                selected_fields.append("胸部（座位）")
            if right_frame.portable_chest_supine.get():
                selected_fields.append("胸部（臥位）")
            if right_frame.portable_abdomen_seated.get():
                selected_fields.append("腹部（座位）")
            if right_frame.portable_abdomen_supine.get():
                selected_fields.append("腹部（臥位）")
        elif test_type == "腹部エコー":
            if right_frame.abdominal_liver.get():
                selected_fields.append("肝臓")
            if right_frame.abdominal_gallbladder.get():
                selected_fields.append("胆のう")
            if right_frame.abdominal_pancreas.get():
                selected_fields.append("膵臓")
            if right_frame.abdominal_spleen.get():
                selected_fields.append("脾臓")
            if right_frame.abdominal_kidney.get():
                selected_fields.append("腎臓")
            if right_frame.abdominal_ureter.get():
                selected_fields.append("尿管")
            if right_frame.abdominal_bladder.get():
                selected_fields.append("膀胱")
            if right_frame.abdominal_aorta.get():
                selected_fields.append("腹部大動脈")
        elif test_type == "一般撮影":
            if right_frame.general_chest_standing.get():
                selected_fields.append("胸部:立位（座位）")
            if right_frame.general_chest_supine.get():
                selected_fields.append("胸部:臥位")
            if right_frame.general_abdomen_standing.get():
                selected_fields.append("腹部:立位（座位）")
            if right_frame.general_abdomen_supine.get():
                selected_fields.append("腹部:臥位")
            if right_frame.general_abdomen_kub.get():
                selected_fields.append("腹部:KUB")
            if right_frame.general_abdomen_contrast_sitting.get():
                selected_fields.append("腹部造影:座位")
            if right_frame.general_abdomen_contrast_supine.get():
                selected_fields.append("腹部造影:臥位")

            if right_frame.general_head_2R.get():
                selected_fields.append("頭部2R")
            if right_frame.general_cervical_spine_2R.get():
                selected_fields.append("頸椎2R")
            if right_frame.general_thoracic_spine_2R.get():
                selected_fields.append("胸椎2R")
            if right_frame.general_lumbar_spine_2R.get():
                selected_fields.append("腰椎2R")
            if right_frame.general_shoulder_2R_right.get():
                selected_fields.append("肩関節2R:右")
            if right_frame.general_shoulder_2R_left.get():
                selected_fields.append("肩関節2R:左")
            if right_frame.general_elbow_2R_right.get():
                selected_fields.append("肘関節2R:右")
            if right_frame.general_elbow_2R_left.get():
                selected_fields.append("肘関節2R:左")
            if right_frame.general_wrist_2R_right.get():
                selected_fields.append("手関節2R:右")
            if right_frame.general_wrist_2R_left.get():
                selected_fields.append("手関節2R:左")
            if right_frame.general_upper_arm_2R_right.get():
                selected_fields.append("上腕2R:右")
            if right_frame.general_upper_arm_2R_left.get():
                selected_fields.append("上腕2R:左")
            if right_frame.general_forearm_2R_right.get():
                selected_fields.append("前腕2R:右")
            if right_frame.general_forearm_2R_left.get():
                selected_fields.append("前腕2R:左")
            if right_frame.general_hand_2R_right.get():
                selected_fields.append("手指2R:右")
            if right_frame.general_hand_2R_left.get():
                selected_fields.append("手指2R:左")
            if right_frame.general_hip_2R_right.get():
                selected_fields.append("股関節2R:右")
            if right_frame.general_hip_2R_left.get():
                selected_fields.append("股関節2R:左")
            if right_frame.general_knee_2R_right.get():
                selected_fields.append("膝関節2R:右")
            if right_frame.general_knee_2R_left.get():
                selected_fields.append("膝関節2R:左")
            if right_frame.general_ankle_2R_right.get():
                selected_fields.append("足関節2R:右")
            if right_frame.general_ankle_2R_left.get():
                selected_fields.append("足関節2R:左")
            if right_frame.general_thigh_2R_right.get():
                selected_fields.append("大腿骨2R:右")
            if right_frame.general_thigh_2R_left.get():
                selected_fields.append("大腿骨2R:左")
            if right_frame.general_lower_leg_2R_right.get():
                selected_fields.append("下腿骨2R:右")
            if right_frame.general_lower_leg_2R_left.get():
                selected_fields.append("下腿骨2R:左")
            if right_frame.general_foot_2R_right.get():
                selected_fields.append("足趾2R:右")
            if right_frame.general_foot_2R_left.get():
                selected_fields.append("足趾2R:左")
            if right_frame.general_rib_2R.get():
                selected_fields.append("肋骨2R")
            if right_frame.general_pelvis_2R.get():
                selected_fields.append("骨盤2R")      
        
                
        if selected_fields:
            output_text += "\n" + "、".join(selected_fields)

        if comments:
            output_text += f"\n\n{comments}"

        # コメント欄の更新
        right_frame.entry_comments.delete("1.0", tk.END)
        right_frame.entry_comments.insert(tk.END, output_text + "\n")
        right_frame.test_type_var.set("")
        
        # Treeviewに出力
        right_frame.output_to_treeview(test_type, selected_fields)
        
       # データを保持
        right_frame.output_to_table_data(test_type, selected_fields)  
       
    #検査指示リストへの出力（ウィジェット上だけの検査リスト）
    def output_to_treeview(self, test_type, selected_fields):
        # まず、検査名を撮影項目として追加し、対応する撮影条件を検索して追加
        test_type_condition_found = False
        for condition in self.conditions_list:
            if test_type == condition["撮影項目"]:
                self.treeview.insert("", "end", values=(test_type, condition["撮影条件"]))
                test_type_condition_found = True
                break
        
        # 検査名に対応する撮影条件が見つからなかった場合、撮影項目としてのみ追加
        if not test_type_condition_found:
            self.treeview.insert("", "end", values=(test_type, ""))

        # 一般撮影とポータブル撮影の場合にのみ、検査項目と対応する撮影条件を追加
        if test_type in ["一般撮影", "ポータブル撮影"]:
            for field in selected_fields:
                field_condition_found = False
                for condition in self.conditions_list:
                    if field == condition["撮影項目"]:
                        self.treeview.insert("", "end", values=(field, condition["撮影条件"]))
                        field_condition_found = True
                        break
                # 検査項目に対応する撮影条件が見つからなかった場合、撮影項目としてのみ追加
                if not field_condition_found:
                    self.treeview.insert("", "end", values=(field, ""))
    #検査指示リスト (PDF出力用のデータ保持)             
    def output_to_table_data(self, test_type, selected_fields):
            # まず、検査名を撮影項目として追加し、対応する撮影条件を検索して追加
            test_type_condition_found = False
            for condition in self.conditions_list:
                if test_type == condition["撮影項目"]:
                    self.table_data.append([test_type, condition["撮影条件"]])
                    test_type_condition_found = True
                    break

            # 検査名に対応する撮影条件が見つからなかった場合、空の文字列を追加
            if not test_type_condition_found:
                self.table_data.append([test_type, ""])

            # 一般撮影とポータブル撮影の場合にのみ、検査項目と対応する撮影条件を追加
            if test_type in ["一般撮影", "ポータブル撮影"]:
                for field in selected_fields:
                    field_condition_found = False
                    for condition in self.conditions_list:
                        if field == condition["撮影項目"]:
                            self.table_data.append([field, condition["撮影条件"]])
                            field_condition_found = True
                            break
                    # 検査項目に対応する撮影条件が見つからなかった場合、空の文字列を追加
                    if not field_condition_found:
                        self.table_data.append([field, ""])

            # generate_pdf メソッドを呼び出す
            self.generate_pdf(self.table_data)
        
         
    # コメント欄をクリアする
    def clear_comments(self):
        # コメント欄をクリアする
        self.entry_comments.delete("1.0", tk.END)
        
        # 検査指示リストをクリアする
        for item in self.treeview.get_children():
            self.treeview.delete(item)
            
        self.table_data = []  # table_data を空のリストにする    
    #検査選択(検査名プルダウン)のクリア
    def update_test_fields(right_frame, event):    
        # 以前のウィジェットをクリア
        for widget in right_frame.test_details_frame.winfo_children():
            widget.destroy()

        # 選択された検査の種類を取得
        test_type = right_frame.test_type_var.get()

        if test_type == "一般撮影":
            right_frame.display_general_radiography_fields()
        elif test_type == "ポータブル撮影":
            right_frame.display_portable_radiography_fields()
        elif test_type == "腹部エコー":
            right_frame.display_abdominal_ultrasound_fields()
        elif test_type == "心エコー":
            right_frame.display_cardiac_ultrasound_fields()
        elif test_type == "その他エコー":
            right_frame.display_other_ultrasound_fields()
    
    #検査の詳細（ノートブック内の情報）
    # 一般撮影の詳細   
    def display_general_radiography_fields(right_frame):
        general_notebook = ttk.Notebook(right_frame.test_details_frame)
        general_notebook.grid(row=1, column=0, sticky="nsew")  

        # ノートブックのタブを追加
        chest_abdomen_frame = ttk.Frame(general_notebook)
        head_spine_frame = ttk.Frame(general_notebook)
        upper_limb_frame = ttk.Frame(general_notebook)
        lower_limb_frame = ttk.Frame(general_notebook)
        others_frame = ttk.Frame(general_notebook)

        general_notebook.add(chest_abdomen_frame, text="胸腹部")
        general_notebook.add(head_spine_frame, text="頭椎体")
        general_notebook.add(upper_limb_frame, text="上肢")
        general_notebook.add(lower_limb_frame, text="下肢")
        general_notebook.add(others_frame, text="その他")
                       
        # 胸腹部のフレームにチェックボックスを配置
        right_frame.general_chest_standing = tk.BooleanVar()
        right_frame.general_chest_supine = tk.BooleanVar()
        right_frame.general_abdomen_standing = tk.BooleanVar()
        right_frame.general_abdomen_supine = tk.BooleanVar()
        right_frame.general_abdomen_kub = tk.BooleanVar()
        right_frame.general_abdomen_contrast_sitting = tk.BooleanVar()
        right_frame.general_abdomen_contrast_supine = tk.BooleanVar()
        
        tk.Label
        tk.Checkbutton(chest_abdomen_frame, text="胸部:立位（座位）", variable=right_frame.general_chest_standing).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="胸部:臥位", variable=right_frame.general_chest_supine).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="腹部:立位（座位）", variable=right_frame.general_abdomen_standing).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="腹部:臥位", variable=right_frame.general_abdomen_supine).grid(row=1, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="腹部:KUB", variable=right_frame.general_abdomen_kub).grid(row=1, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="腹部造影:座位", variable=right_frame.general_abdomen_contrast_sitting).grid(row=2, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(chest_abdomen_frame, text="腹部造影:臥位", variable=right_frame.general_abdomen_contrast_supine).grid(row=2, column=1, sticky="w", padx=5, pady=5)

        # 頭椎体のフレームにチェックボックスを配置 
        right_frame.general_head_2R = tk.BooleanVar()
        right_frame.general_cervical_spine_2R = tk.BooleanVar()
        right_frame.general_thoracic_spine_2R = tk.BooleanVar()
        right_frame.general_lumbar_spine_2R = tk.BooleanVar()

        tk.Checkbutton(head_spine_frame, text="頭部2R", variable=right_frame.general_head_2R).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(head_spine_frame, text="頸椎2R", variable=right_frame.general_cervical_spine_2R).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(head_spine_frame, text="胸椎2R", variable=right_frame.general_thoracic_spine_2R).grid(row=0, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(head_spine_frame, text="腰椎2R", variable=right_frame.general_lumbar_spine_2R).grid(row=0, column=3, sticky="w", padx=5, pady=5)

        # 上肢のフレームにチェックボックスを配置
        right_frame.general_shoulder_2R_right = tk.BooleanVar()
        right_frame.general_shoulder_2R_left = tk.BooleanVar()
        right_frame.general_elbow_2R_right = tk.BooleanVar()
        right_frame.general_elbow_2R_left = tk.BooleanVar()
        right_frame.general_wrist_2R_right = tk.BooleanVar()
        right_frame.general_wrist_2R_left = tk.BooleanVar()
        right_frame.general_upper_arm_2R_right = tk.BooleanVar()
        right_frame.general_upper_arm_2R_left = tk.BooleanVar()
        right_frame.general_forearm_2R_right = tk.BooleanVar()
        right_frame.general_forearm_2R_left = tk.BooleanVar()
        right_frame.general_hand_2R_right = tk.BooleanVar()
        right_frame.general_hand_2R_left = tk.BooleanVar()

        tk.Checkbutton(upper_limb_frame, text="肩関節2R:右", variable=right_frame.general_shoulder_2R_right).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="肩関節2R:左", variable=right_frame.general_shoulder_2R_left).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="肘関節2R:右", variable=right_frame.general_elbow_2R_right).grid(row=0, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="肘関節2R:左", variable=right_frame.general_elbow_2R_left).grid(row=0, column=3, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="手関節2R:右", variable=right_frame.general_wrist_2R_right).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="手関節2R:左", variable=right_frame.general_wrist_2R_left).grid(row=1, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="上腕2R:右", variable=right_frame.general_upper_arm_2R_right).grid(row=1, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="上腕2R:左", variable=right_frame.general_upper_arm_2R_left).grid(row=1, column=3, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="前腕2R:右", variable=right_frame.general_forearm_2R_right).grid(row=2, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="前腕2R:左", variable=right_frame.general_forearm_2R_left).grid(row=2, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="手指2R:右", variable=right_frame.general_hand_2R_right).grid(row=2, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(upper_limb_frame, text="手指2R:左", variable=right_frame.general_hand_2R_left).grid(row=2, column=3, sticky="w", padx=5, pady=5)

        # 下肢のフレームにチェックボックスを配置
        right_frame.general_hip_2R_right = tk.BooleanVar()
        right_frame.general_hip_2R_left = tk.BooleanVar()
        right_frame.general_knee_2R_right = tk.BooleanVar()
        right_frame.general_knee_2R_left = tk.BooleanVar()
        right_frame.general_ankle_2R_right = tk.BooleanVar()
        right_frame.general_ankle_2R_left = tk.BooleanVar()
        right_frame.general_thigh_2R_right = tk.BooleanVar()
        right_frame.general_thigh_2R_left = tk.BooleanVar()
        right_frame.general_lower_leg_2R_right = tk.BooleanVar()
        right_frame.general_lower_leg_2R_left = tk.BooleanVar()
        right_frame.general_foot_2R_right = tk.BooleanVar()
        right_frame.general_foot_2R_left = tk.BooleanVar()
        tk.Checkbutton(lower_limb_frame, text="股関節2R:右", variable=right_frame.general_hip_2R_right).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="股関節2R:左", variable=right_frame.general_hip_2R_left).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="膝関節2R:右", variable=right_frame.general_knee_2R_right).grid(row=0, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="膝関節2R:左", variable=right_frame.general_knee_2R_left).grid(row=0, column=3, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="足関節2R:右", variable=right_frame.general_ankle_2R_right).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="足関節2R:左", variable=right_frame.general_ankle_2R_left).grid(row=1, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="大腿骨2R:右", variable=right_frame.general_thigh_2R_right).grid(row=1, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="大腿骨2R:左", variable=right_frame.general_thigh_2R_left).grid(row=1, column=3, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="下腿骨2R:右", variable=right_frame.general_lower_leg_2R_right).grid(row=2, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="下腿骨2R:左", variable=right_frame.general_lower_leg_2R_left).grid(row=2, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="足趾2R:右", variable=right_frame.general_foot_2R_right).grid(row=2, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(lower_limb_frame, text="足趾2R:左", variable=right_frame.general_foot_2R_left).grid(row=2, column=3, sticky="w", padx=5, pady=5)

        # その他のフレームにチェックボックスを配置
        right_frame.general_rib_2R = tk.BooleanVar()
        right_frame.general_pelvis_2R = tk.BooleanVar()
        tk.Checkbutton(others_frame, text="肋骨2R", variable=right_frame.general_rib_2R).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(others_frame, text="骨盤2R", variable=right_frame.general_pelvis_2R).grid(row=0, column=1, sticky="w", padx=5, pady=5)

        # その他のフレームにチェックボックスを配置
        right_frame.general_rib_2R = tk.BooleanVar()
        right_frame.general_pelvis_2R = tk.BooleanVar()
        tk.Checkbutton(others_frame, text="肋骨2R", variable=right_frame.general_rib_2R).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(others_frame, text="骨盤2R", variable=right_frame.general_pelvis_2R).grid(row=0, column=1, sticky="w", padx=5, pady=5)

        # 各列に均一な幅を設定
        for col in range(4):
            right_frame.test_details_frame.grid_columnconfigure(col, weight=1, minsize=100)
    #ポータブル撮影の詳細
    def display_portable_radiography_fields(right_frame):
        tk.Label(right_frame.test_details_frame).grid(row=1, column=0)        
    # チェックボックスを配置するための変数
        right_frame.portable_chest_seated = tk.BooleanVar()
        right_frame.portable_chest_supine = tk.BooleanVar()
        right_frame.portable_abdomen_seated = tk.BooleanVar()
        right_frame.portable_abdomen_supine = tk.BooleanVar()

        # 見出し
        tk.Label(right_frame.test_details_frame, text="胸部：").grid(row=0, column=0, sticky="w")
        tk.Checkbutton(right_frame.test_details_frame, text="座位", variable=right_frame.portable_chest_seated).grid(row=0, column=1, sticky="w")
        tk.Checkbutton(right_frame.test_details_frame, text="臥位", variable=right_frame.portable_chest_supine).grid(row=0, column=2, sticky="w")

        tk.Label(right_frame.test_details_frame, text="腹部：").grid(row=1, column=0, sticky="w")
        tk.Checkbutton(right_frame.test_details_frame, text="座位", variable=right_frame.portable_abdomen_seated).grid(row=1, column=1, sticky="w")
        tk.Checkbutton(right_frame.test_details_frame, text="臥位", variable=right_frame.portable_abdomen_supine).grid(row=1, column=2, sticky="w")
    #腹部エコーの詳細
    def display_abdominal_ultrasound_fields(right_frame):
        # チェックボックスを配置するための変数
        right_frame.abdominal_liver = tk.BooleanVar()
        right_frame.abdominal_gallbladder = tk.BooleanVar()
        right_frame.abdominal_pancreas = tk.BooleanVar()
        right_frame.abdominal_spleen = tk.BooleanVar()
        right_frame.abdominal_kidney = tk.BooleanVar()
        right_frame.abdominal_ureter = tk.BooleanVar()
        right_frame.abdominal_bladder = tk.BooleanVar()
        right_frame.abdominal_aorta = tk.BooleanVar()

         # 各臓器ごとのチェックボックス
        tk.Checkbutton(right_frame.test_details_frame, text="肝臓", variable=right_frame.abdominal_liver).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(right_frame.test_details_frame, text="胆のう", variable=right_frame.abdominal_gallbladder).grid(row=0, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(right_frame.test_details_frame, text="膵臓", variable=right_frame.abdominal_pancreas).grid(row=0, column=2, sticky="w", padx=5, pady=5)
        tk.Checkbutton(right_frame.test_details_frame, text="脾臓", variable=right_frame.abdominal_spleen).grid(row=0, column=3, sticky="w", padx=5, pady=5)

        tk.Checkbutton(right_frame.test_details_frame, text="腎臓", variable=right_frame.abdominal_kidney).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        tk.Checkbutton(right_frame.test_details_frame, text="尿管", variable=right_frame.abdominal_ureter).grid(row=1, column=1, sticky="w", padx=5, pady=5)
        tk.Checkbutton(right_frame.test_details_frame, text="膀胱", variable=right_frame.abdominal_bladder).grid(row=1, column=2, sticky="w", padx=5, pady=5)

        tk.Checkbutton(right_frame.test_details_frame, text="腹部大動脈", variable=right_frame.abdominal_aorta).grid(row=2, column=0, sticky="w", padx=5, pady=5)

        # 各列に均一な幅を設定
        for col in range(4):
            right_frame.test_details_frame.grid_columnconfigure(col, weight=1, minsize=100)
    #心エコーの詳細
    def display_cardiac_ultrasound_fields(right_frame):
        tk.Label(right_frame.test_details_frame, text="").grid(row=1, column=0)
    #その他エコーの詳細
    def display_other_ultrasound_fields(right_frame):
        tk.Label(right_frame.test_details_frame, text="").grid(row=1, column=0)
    
        
    # 入力情報をまとめる
    def generate_pdf(self, table_data):
        try:
           # 患者情報を取得
           self.patient_info = {
               "患者ID": self.entry_patient_id.get(),
               "患者氏名": self.patient_name_entry.get(),
               "生年月日": self.birthday_entry.get(),
               "年齢": self.age_entry.get(),
               "性別": self.gender_entry.get(),
               "病棟": self.ward_entry.get(),
               "依頼医": self.doctor_name_val.cget("text"),
               "検査日": self.entry_inspection_date.get(),
               "検査目的": self.entry_diagnosis_purpose.get("1.0", "end-1c"),
               "出力日時": datetime.now().strftime("%Y%m%d_%H%M%S"),
               "検査指示": self.entry_comments.get("1.0", "end-1c")
           }
           
            
              
           # データを確認するために print
           print("Table Data:")
           for row in self.table_data:
            print(row)
           

           # 取得した情報をprint
           for key, value in self.patient_info.items():
               print(f"{key}: {value}")
               
           
           # 準備完了したデータを属性として保持
           self.table_data = table_data
           
        except Exception as e:
            print(f"Error: {e}")
    
    # PDF生成ボタンが押されたときの処理、入力内容をチェック
    def on_generate_pdf_button_click(self):
        # 患者情報を取得
        self.patient_info = {
            "患者ID": self.entry_patient_id.get(),
            "患者氏名": self.patient_name_entry.get(),
            "生年月日": self.birthday_entry.get(),
            "年齢": self.age_entry.get(),
            "性別": self.gender_entry.get(),
            "病棟": self.ward_entry.get(),
            "依頼医": self.doctor_name_val.cget("text"),
            "検査日": self.entry_inspection_date.get(),
            "検査目的": self.entry_diagnosis_purpose.get("1.0", "end-1c"),
            "出力日時": datetime.now().strftime("%Y%m%d_%H%M%S"),
            "検査指示": self.entry_comments.get("1.0", "end-1c")
        }

        # 入力内容のチェック
        for key, value in self.patient_info.items():
            if not value:
                messagebox.showerror("入力エラー", f"{key} が入力されていません。")
                return

        # 入力チェックを通過したらPDFを生成
        self.create_pdf()
        
    
    #PDF出力設定  
    def create_pdf(self):
        
        global initial_output_folder_path

        # 初期設定がされていない場合のエラーハンドリング
        if not initial_output_folder_path:
            messagebox.showerror("エラー", "出力フォルダが指定されていません。設定メニューから出力フォルダを指定してください。")
            return
        
        # PDFファイル名を指定のフォルダで生成
        file_name = os.path.join(initial_output_folder_path, f"{self.patient_info['患者氏名']}_{self.patient_info['検査日']}_{self.patient_info['依頼医']}_{self.patient_info['出力日時']}.pdf")
         
        
        c = canvas.Canvas(file_name, pagesize=A4)
        width, height = A4
        
        
        
        # 日本語フォントを登録
        pdfmetrics.registerFont(TTFont('MSMincho', 'C:/Windows/Fonts/msgothic.ttc'))

        # 見出しを中央上部に追加
        c.setFont('MSMincho', 30)
        c.drawCentredString(width / 2, height - 70, "X線撮影照射録")

        #タイトル
        c.setFont('MSMincho', 18)
        # 患者情報（タイトル）
        c.drawCentredString(85, height - 140, "患者情報")
        # 検査日（タイトル）
        c.drawString(340, height - 140, f"検査日: {self.patient_info['検査日']}")
        # 検査指示（タイトル）
        c.drawString(350, height - 180, f"検査指示")
        # 検査目的（タイトル）
        c.drawString(50, height - 360, f"検査目的")
        # 検査目検査指示リスト（タイトル）
        c.drawString(50, height - 460, f"検査指示リスト")
        
        # 枚数（タイトル）
        c.setFont('MSMincho', 15)
        c.drawString(width - 90, height - 460, f"枚数")

        # 項目詳細
        c.setFont('MSMincho', 14)

        # 患者情報の基本情報を書き込む        
        c.drawString(50, height - 170, f"患者ID: {self.patient_info['患者ID']}")
        c.drawString(50, height - 190, f"患者氏名: {self.patient_info['患者氏名']}")        
        c.drawString(50, height - 210, f"生年月日: {self.patient_info['生年月日']}")
        c.drawString(50, height - 230, f"年齢: {self.patient_info['年齢']}")
        c.drawString(50, height - 250, f"性別: {self.patient_info['性別']}")
        c.drawString(50, height - 270, f"病棟: {self.patient_info['病棟']}")
        c.drawString(50, height - 290, f"依頼医: {self.patient_info['依頼医']}")
        c.setFont('MSMincho', 12)
        c.drawString(50, height - 330, f"検査ID: {self.uuid}")
        
        # 出力日時
        c.setFont('MSMincho', 14) 
        output_date = self.patient_info['出力日時']        
        c.drawString(50, height - 310, f"出力日時: {output_date}")
       
        
        # 検査指示の内容の編集（コメント欄から）
        text_object = c.beginText(350, height - 210)  # 初期位置
        text_object.setFont('MSMincho', 12)
        max_width = 17  # 折り返しのための最大幅（文字数）

        y_position = height - 210  # 初期位置のY座標

        # 検査名の順序を指定
        inspection_order = ["一般撮影", "ポータブル撮影", "腹部エコー", "心エコー", "その他エコー"]

        # 検査指示を行ごとに分割
        lines = self.patient_info['検査指示'].splitlines()

        # 検査名ごとに検査項目をグループ化する
        grouped_inspections = {key: [] for key in inspection_order}
        other_inspections = []

        current_inspection = None
        for line in lines:
            line = line.strip()
            if line in inspection_order:
               if current_inspection is not None and not grouped_inspections[current_inspection]:
                  grouped_inspections[current_inspection].append("")  # 検査名だけの項目を追加
               current_inspection = line
               grouped_inspections[current_inspection].append("")  # 検査名だけの場合も考慮
            elif current_inspection:
               grouped_inspections[current_inspection].append(line)
            else:
              other_inspections.append(line)
        
        for inspection, items in grouped_inspections.items():
            print(f"{inspection}: {items}")
            
        #指定された順序で検査名とその項目を描画
        for inspection in inspection_order:
            if grouped_inspections[inspection]:               
               text_object.setFont('MSMincho', 14)  # 検査名のフォントサイズを大きく
               text_object.setTextOrigin(350, y_position)
               text_object.textLine(inspection)
               # 波線を描画
               text_width = c.stringWidth(inspection, 'MSMincho', 14)
               self.draw_wavy_line(c, 350, y_position - 5, 350 + text_width)
               
               y_position -= 22  # 行間の調整
               text_object.setFont('MSMincho', 12)  # 検査項目のフォントサイズを戻す
               for item in grouped_inspections[inspection]:
                   wrapped_lines = textwrap.wrap(item, width=max_width)
                   for wrapped_line in wrapped_lines:
                       text_object.setTextOrigin(350, y_position)
                       text_object.textLine(wrapped_line)
                       y_position -= 22  # 行間の調整
               

        # 残りの検査名とその項目を描画
        for line in other_inspections:
            wrapped_lines = textwrap.wrap(line, width=max_width)
            for wrapped_line in wrapped_lines:
                text_object.setFont('MSMincho', 12)
                text_object.setTextOrigin(350, y_position)
                text_object.textLine(wrapped_line)
                y_position -= 22  # 行間の調整
                
        
        c.drawText(text_object)     #ここまでが検査指示内容の編集
                
        # 検査目的の内容
        text_object = c.beginText(50, height - 390)
        text_object.setFont('MSMincho', 14)
        max_width = 30  # 折り返しのための最大幅（文字数
        for line in self.patient_info['検査目的'].splitlines():
            wrapped_lines = textwrap.wrap(line, width=max_width)
            for wrapped_line in wrapped_lines:
                text_object.textLine(wrapped_line)
        c.drawText(text_object)

         
        
        # 検査指示リストの生成
        inspection_order = ["一般撮影", "ポータブル撮影", "腹部エコー", "心エコー", "その他エコー"]

        # グループ化のための辞書を初期化
        grouped_data = {}
        current_exam = None

        # データをループしてグループ化
        for row in self.table_data:
            if row[0] in inspection_order:
                # 新しい検査名が出てきたら、それをキーとして辞書に追加
                current_exam = row[0]
                grouped_data[current_exam] = [row]
            elif current_exam:
                # 現在の検査名に検査項目を追加
                grouped_data[current_exam].append(row)

        # 並び替え
        sorted_table_data = []
        for key in inspection_order:
            if key in grouped_data:
                sorted_table_data.extend(grouped_data[key])

        # デバッグ用出力: 並べ替えたテーブルデータを表示
        print("並べ替えたテーブルデータ:")
        for row in sorted_table_data:
            print(row)
    
        c.setFont('MSMincho', 13)
        y_position = height - 490
        for row in sorted_table_data:
            c.drawString(50, y_position, f"{row[0]}: {row[1]}")
            # 検査名が特定のリストに含まれる場合に破線を引く
            if row[0] in inspection_order:
                self.draw_dashed_line(c, 45, y_position - 5, width - 45, y_position - 5)  # 破線の描画
            y_position -= 30  # 行間の調整     ここまでが 検査指示リストの生成
        
        
        
        #撮影技師
        c.setFont('MSMincho', 18)
        c.drawString(70, height - 790, "撮影技師      有馬  ")        
        #医師署名        # 薄いグレーの背景色を設定
        c.setFillColorRGB(0.8, 0.8, 0.8)
        text_width = c.stringWidth("医師署名", 'MSMincho', 18)
        c.rect(300, height - 796, text_width, 24, fill=1, stroke=0)  # 背景を描画
        # テキストの色を黒に戻して文字を描く
        c.setFillColorRGB(0, 0, 0)
        c.setFont('MSMincho', 18)
        c.drawString(300, height - 790, "医師署名")
        #病院名
        c.setFont('MSMincho', 10)
        c.drawCentredString(width / 2, height - 820, "出水郡医師会立 第二病院 診療放射線科")
        
        # 補助線を引く
        #横線を追加
        c.line(30, height - 100, width - 30, height - 100) #蓋
        c.line(45, height - 145, width - 45, height - 145) #患者情報タイトル下線
        c.line(345, height - 185, width - 45, height - 185) #検査指示横線
        c.line(45, height - 365, width - 45, height - 365) #検査目的タイトル下線
        c.line(45, height - 465, width - 45, height - 465) #リストタイトル下線       
        c.line(30, height - 800, width - 30, height - 800) #底
        
        c.line(150, height - 82, width - 150, height - 82) #照射録二重下線
        c.line(150, height - 85, width - 150, height - 85) 
        
        # 縦線を追加
        c.line(30, height - 100, 30, height - 800)  # 左側の縦線
        c.line(width - 30, height - 100, width - 30, height - 800)  # 右側の縦線
        
        #破線
        ander_position = height - 820  #病院名下線
        self.draw_dashed_line(c, 190, ander_position - 5, width - 190, ander_position - 5)
        over_position = height - 760  #技師医師名上線
        self.draw_dashed_line(c, 45, over_position - 1, width - 45, over_position - 1)
        barline_position_start = height - 170  # 始点のy座標
        barline_position_end = height - 330  # 終点のy座標
        self.draw_dashed_line(c, 335, barline_position_start, 335, barline_position_end)

        
        c.showPage()
        # PDFを保存
        c.save()
        
                
        # 生成したPDFを開く
        self.open_generated_pdf(file_name)
    
    #PDFを開く  
    def open_generated_pdf(self, file_name):
        try:
            if os.path.exists(file_name):
                os.system(f'start "" "{file_name}"')
            else:
                messagebox.showerror("エラー", f"ファイルが存在しません:\n{file_name}")
        except Exception as e:
            messagebox.showerror("エラー", f"開けませんでした:\n{e}")
    
    #破線  
    def draw_dashed_line(self, c, x1, y1, x2, y2):
        c.setDash(3, 3)  # 破線の設定
        c.line(x1, y1, x2, y2)  # 破線を描画
        c.setDash(1, 0)  # 破線の設定をリセット
    # 波線を描画する関数
    def draw_wavy_line(self, c, x1, y1, x2):
        amplitude = 2  # 波線の振幅
        wavelength = 6  # 波線の波長
        x2 = int(x2)  # x2を整数に変換
        x = x1
        while x < x2:
            c.line(x, y1, x + wavelength // 2, y1 + amplitude)
            c.line(x + wavelength // 2, y1 + amplitude, x + wavelength, y1)
            x += wavelength
    
    def on_close(self):
        # ウィンドウが閉じられたときに実行する処理
        self.parent.show_window()
        self.destroy()
    

# 患者新規登録
class RegisterPatientWindow(tk.Toplevel):
    def __init__(self, parent, logged_in_doctor, db_file):
        super().__init__(parent)
        self.title("患者新規登録・更新 -- ログイン: " + logged_in_doctor)
        self.geometry("420x300")
        self.parent = parent
        self.logged_in_doctor = logged_in_doctor
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.db_file = db_file
        
        # ウィンドウを中央に配置
        self.update_idletasks()
        self.tk.call('tk::PlaceWindow', self._w, 'center')
        

        # 初期患者情報を格納するための属性を初期化
        self.initial_patient_info = None

        # 患者ID入力
        self.label_patient_id = tk.Label(self, text="患者ID:")
        self.label_patient_id.grid(row=0, column=0, padx=10, pady=5, sticky="w")
        self.entry_patient_id = tk.Entry(self, width=15)
        self.entry_patient_id.grid(row=0, column=1, padx=10, pady=5, sticky="w")
        self.entry_patient_id.focus_force()  # フォーカスをセット
        
        self.button_get_info = tk.Button(self, text="情報取得", command=self.get_patient_info)
        self.button_get_info.grid(row=0, column=2, padx=10, pady=5, sticky="w")

        # 患者氏名入力
        self.label_patient_name = tk.Label(self, text="患者氏名（全角カナ）:")
        self.label_patient_name.grid(row=1, column=0, padx=10, pady=5, sticky="w")
        self.patient_name_entry = tk.Entry(self, width=30)
        self.patient_name_entry.grid(row=1, column=1, columnspan=2, padx=10, pady=5, sticky="w")

        # 生年月日選択ウィジェット
        self.create_birthday_selector()

        # 性別選択
        self.label_gender = tk.Label(self, text="性別:")
        self.label_gender.grid(row=3, column=0, padx=10, pady=5, sticky="w")

        self.gender_var = tk.StringVar()
        self.gender_var.set("0")  # デフォルト選択を設定
        genders = ["男", "女"]
        for i, gender in enumerate(genders):
            tk.Radiobutton(self, text=gender, variable=self.gender_var, value=gender).grid(row=3, column=i+1, padx=10, pady=5, sticky="w")

        # 病棟選択
        self.label_ward = tk.Label(self, text="病棟:")
        self.label_ward.grid(row=4, column=0, padx=10, pady=5, sticky="w")

        self.ward_var = tk.StringVar()
        self.ward_var.set("0")  # デフォルト選択を設定
        wards = ["1", "2", "3"]
        for i, ward in enumerate(wards):
            tk.Radiobutton(self, text=ward, variable=self.ward_var, value=ward).grid(row=4, column=i+1, padx=10, pady=5, sticky="w")

        # 個別ID表示
        self.label_individual_id = tk.Label(self, text="個別ID:")
        self.label_individual_id.grid(row=5, column=0, padx=10, pady=5, sticky="w")
        self.individual_id_display = tk.Label(self, text="")
        self.individual_id_display.grid(row=5, column=1, columnspan=2, padx=10, pady=5, sticky="w")

        # 登録ボタン
        self.register_button = tk.Button(self, text="登録", command=self.register_or_edit_patient)
        self.register_button.grid(row=6, column=0, columnspan=3, pady=10)

    # SQLiteデータベースからデータを取得
    def get_patient_info(self):
        self.clear_patient_info()  # 患者ID以外の入力情報をクリア
        self.initial_patient_info = None  # 前回一時保存した患者情報をクリア
        
        try:
            conn = sqlite3.connect(self.db_file)
            self.cursor = conn.cursor()
            # patientsテーブルからデータを取得
            self.df = pd.read_sql_query("SELECT * FROM patients", conn)
            conn.close()
        
        except sqlite3.Error as e:
            messagebox.showerror("エラー", f"SQLiteデータベースの接続またはクエリ実行中にエラーが発生しました: {e}")
        
        # 入力IDとデータベースの照合
        patient_id = self.entry_patient_id.get()
        if not patient_id:
            messagebox.showinfo("エラー", "IDが入力されていません。")
            return

        try:
            patient_id = int(patient_id)
        except ValueError:
            messagebox.showinfo("エラー", "IDは整数で入力してください。")
            return

        matching_rows = self.df[self.df['ID'] == patient_id]


        if not matching_rows.empty:
            patient_info = matching_rows[['ID', 'シメイ', '生年月日', '性別', '病棟', '個別ID', 'version']].iloc[0].to_dict()
            self.display_patient_info(patient_info)
            self.save_initial_patient_info(patient_info)  # 初期情報を保存
        else:
            self.gender_var.set("0")  # 新規患者のため性別の初期値をクリア
            self.ward_var.set("0")  # 新規患者のため病棟の初期値をクリア
            self.individual_id_display.config(text=self.generate_individual_id())  # 仮の個別IDを発行
            messagebox.showinfo("エラー", "該当する番号が見つかりませんでした。")
        
    # 患者情報表示
    def display_patient_info(self, patient_info):
        self.patient_name_entry.delete(0, tk.END)
        self.patient_name_entry.insert(0, patient_info['シメイ'])  # 'シメイ'

        birthdate_str = str(patient_info['生年月日']).split()[0]  # '生年月日'
        self.display_birthdate(birthdate_str)

        self.gender_var.set(patient_info['性別'])  # '性別'
        self.ward_var.set(str(patient_info['病棟']))  # '病棟'
        self.individual_id_display.config(text=str(int(patient_info['個別ID'])))

    #生年月日の選択メソッド
    def display_birthdate(self, birthdate_str):
        year, month, day = birthdate_str.split('-')

        # 年のコンボボックスの値を設定する
        self.year_combobox.set(f"{year}（{self.to_japanese_era(int(year))}）")

        # 月のコンボボックスの値を設定する
        self.month_combobox.set(month)

        # 日のコンボボックスの値を設定する
        self.day_combobox.set(day)
    
    # 生年月日選択ウィジェットの作成
    def create_birthday_selector(self):
        frame_birthday = tk.Frame(self)
        frame_birthday.grid(row=2, column=0, columnspan=3, padx=10, pady=5, sticky="w")

        tk.Label(frame_birthday, text="生年月日:").grid(row=0, column=0, padx=5, pady=5)

        current_year = 2024  # 現在の年を設定
        years = [f"{year}（{self.to_japanese_era(year)}）" for year in range(1900, current_year + 1)]
        self.year_combobox = ttk.Combobox(frame_birthday, values=years, state="readonly", width=15)
        self.year_combobox.set("選択してください")
        self.year_combobox.grid(row=0, column=1, padx=5, pady=5)

        months = [f"{month:02d}" for month in range(1, 13)]
        self.month_combobox = ttk.Combobox(frame_birthday, values=months, state="readonly", width=5)
        self.month_combobox.set("選択してください")
        self.month_combobox.grid(row=0, column=2, padx=5, pady=5)

        days = [f"{day:02d}" for day in range(1, 32)]
        self.day_combobox = ttk.Combobox(frame_birthday, values=days, state="readonly", width=5)
        self.day_combobox.set("選択してください")
        self.day_combobox.grid(row=0, column=3, padx=5, pady=5)

    # 年号変換
    def to_japanese_era(self, year):
        if year >= 2019:
            return f"令和{year - 2018}年"
        elif year >= 1989:
            return f"平成{year - 1988}年"
        elif year >= 1926:
            return f"昭和{year - 1925}年"
        elif year >= 1912:
            return f"大正{year - 1911}年"
        else:
            return f"明治{year - 1867}年"
        
    #個別IDの発行
    def generate_individual_id(self):
        try:
            conn = sqlite3.connect(self.db_file)
            cursor = conn.cursor()
            cursor.execute("SELECT MAX(個別ID) FROM patients")
            max_id = cursor.fetchone()[0]
            if max_id is None:
                new_id = '9000001'
            else:
                new_id = str(int(max_id) + 1)
            conn.close()
            return new_id
        except sqlite3.Error as e:
            messagebox.showerror("エラー", f"個別IDの生成中にエラーが発生しました: {e}")
            return ""

            
    # 新規登録または編集するデータを取得、入力内容の確認
    def register_or_edit_patient(self):
        try:
            new_info = {
                'ID': int(self.entry_patient_id.get()),  # IDを整数型に変換
                'シメイ': self.patient_name_entry.get(),
                '生年月日': f"{int(self.year_combobox.get().split('（')[0]):04d}-{int(self.month_combobox.get()):02d}-{int(self.day_combobox.get()):02d}",
                '性別': self.gender_var.get(),
                '病棟': int(self.ward_var.get()),  # 病棟を整数型に変換
                '個別ID': int(self.individual_id_display.cget('text'))  # 個別IDを整数型に変換
            }
        except ValueError:
            messagebox.showerror("エラー", "患者情報はすべて入力して下さい。")
            return

        # 全角カナとスペースのみのチェック
        if not re.fullmatch(r'[\u30A0-\u30FF　]+', new_info['シメイ']):
            messagebox.showerror("エラー", "患者氏名は全角カナとスペースのみで入力してください。")
            return

        # その他の必須項目のチェック
        for key, value in new_info.items():
            if key != '個別ID' and not value:  # 個別IDを除くすべてのフィールドが空でないことを確認
                messagebox.showerror("エラー", f"{key} が入力されていません。")
                return

        if not self.initial_patient_info:
            # 新規登録の場合は旧情報を表示せず、新情報だけを表示
            self.show_confirmation_dialog(None, new_info)
        else:
            # 編集の場合は旧情報と新情報を横に並べて表示
            self.show_confirmation_dialog(self.initial_patient_info, new_info)
     
    # 登録・編集実行    
    def show_confirmation_dialog(self, initial_info, new_info):
        popup = tk.Toplevel(self)
        popup.title("情報確認")
        popup.geometry("400x300")  # サイズは調整可能

        # メインフレームを作成
        main_frame = tk.Frame(popup, bd=2, relief=tk.SOLID)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 左右のフレームを作成
        left_frame = tk.Frame(main_frame, padx=10, pady=10, bd=2, relief=tk.SOLID)
        left_frame.grid(row=0, column=0, sticky="ns", padx=5, pady=5)

        right_frame = tk.Frame(main_frame, padx=10, pady=10, bd=2, relief=tk.SOLID)
        right_frame.grid(row=0, column=1, sticky="ns", padx=5, pady=5)

        # 旧情報を左側に表示
        if initial_info:
            tk.Label(left_frame, text="変更前の情報", font=("Arial", 12, "bold")).pack(pady=5)
            tk.Label(left_frame, text=f"ID: {initial_info['ID']}").pack(anchor=tk.W)
            tk.Label(left_frame, text=f"シメイ: {initial_info['シメイ']}").pack(anchor=tk.W)
            tk.Label(left_frame, text=f"生年月日: {initial_info['生年月日']}").pack(anchor=tk.W)
            tk.Label(left_frame, text=f"性別: {initial_info['性別']}").pack(anchor=tk.W)
            tk.Label(left_frame, text=f"病棟: {initial_info['病棟']}").pack(anchor=tk.W)
            tk.Label(left_frame, text=f"個別ID: {initial_info['個別ID']}").pack(anchor=tk.W)
        else:
            tk.Label(left_frame, text="新規登録").pack(anchor=tk.W)

        # 新情報を右側に表示
        tk.Label(right_frame, text="変更後の情報", font=("Arial", 12, "bold")).pack(pady=5)
        tk.Label(right_frame, text=f"ID: {new_info['ID']}").pack(anchor=tk.W)
        tk.Label(right_frame, text=f"シメイ: {new_info['シメイ']}").pack(anchor=tk.W)
        tk.Label(right_frame, text=f"生年月日: {new_info['生年月日']}").pack(anchor=tk.W)
        tk.Label(right_frame, text=f"性別: {new_info['性別']}").pack(anchor=tk.W)
        tk.Label(right_frame, text=f"病棟: {new_info['病棟']}").pack(anchor=tk.W)
        tk.Label(right_frame, text=f"個別ID: {new_info['個別ID']}").pack(anchor=tk.W)

        # ボタンをメインフレームの中央下に配置
        confirm_button = tk.Button(main_frame, text="はい", command=lambda:  [popup.destroy(), self.execute_registration_or_edit(new_info)])
        confirm_button.grid(row=1, column=0, padx=10, pady=10, sticky="e")

        cancel_button = tk.Button(main_frame, text="いいえ", command=popup.destroy)
        cancel_button.grid(row=1, column=1, padx=10, pady=10, sticky="w")

        # メインフレームのサイズ調整
        main_frame.grid_rowconfigure(0, weight=1)
        main_frame.grid_rowconfigure(1, weight=0)
        main_frame.grid_columnconfigure(0, weight=1)
        main_frame.grid_columnconfigure(1, weight=1)

        popup.mainloop()

    
    # 登録または編集処理実行
    def execute_registration_or_edit(self, new_info):
        try:
            conn = sqlite3.connect(self.db_file)
            cursor = conn.cursor()

            print("Executing registration or edit with new info:", new_info)

            if new_info['個別ID'] in self.df['個別ID'].astype(int).values:
                existing_patient = self.df[self.df['個別ID'] == new_info['個別ID']]
                if new_info['ID'] not in self.df[self.df['個別ID'] != new_info['個別ID']]['ID'].astype(int).values:
                    update_query = """
                    UPDATE patients
                    SET シメイ = ?, 生年月日 = ?, 性別 = ?, 病棟 = ?, ID = ?, version = version + 1
                    WHERE 個別ID = ?
                    """
                    cursor.execute(update_query, (new_info['シメイ'], new_info['生年月日'], new_info['性別'], new_info['病棟'], new_info['ID'], new_info['個別ID']))
                    conn.commit()
                    messagebox.showinfo("情報", "患者情報が更新されました。")
                    self.save_registration_history(self.initial_patient_info, new_info, action="update")
                else:
                    messagebox.showerror("エラー", "入力されたIDは既に他の患者に使用されています。")
            else:
                if new_info['ID'] not in self.df['ID'].astype(int).values:
                    insert_query = """
                    INSERT INTO patients (ID, シメイ, 生年月日, 性別, 病棟, 個別ID, version)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """
                    cursor.execute(insert_query, (new_info['ID'], new_info['シメイ'], new_info['生年月日'], new_info['性別'], new_info['病棟'], new_info['個別ID'], 0))
                    conn.commit()
                    messagebox.showinfo("情報", "患者情報が登録されました。")
                    self.save_registration_history(None, new_info, action="insert")
                else:
                    messagebox.showerror("エラー", "入力されたIDは既に他の患者に使用されています。")
    
            self.clear_patient_info()
            conn.close()
        except Exception as e:
            messagebox.showerror("エラー", f"エラーが発生しました: {e}")
            print("Error during registration or edit:", e)

           
    # 初期患者情報の保存
    def save_initial_patient_info(self, patient_info):
        self.initial_patient_info = patient_info
    


    
    # 登録履歴の保存
    def save_registration_history(self, initial_info, new_info, action):
        try:
            conn = sqlite3.connect(self.db_file)
            cursor = conn.cursor()
            
            # トランザクションの開始
            conn.execute("BEGIN TRANSACTION")
            
            # テーブルが存在するか確認
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='patients_version';")
            if cursor.fetchone() is None:
                raise ValueError("The 'patients_version' table does not exist.")
            
            if action == "insert":
                # 新規登録の履歴を保存
                cursor.execute(
                    "INSERT INTO patients_version (ID, シメイ, 生年月日, 性別, 病棟, 個別ID, changed_by, change_date, version, action) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        new_info['ID'],
                        new_info['シメイ'],
                        new_info['生年月日'],
                        new_info['性別'],
                        new_info['病棟'],
                        new_info['個別ID'],
                        self.logged_in_doctor,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        0,
                        "insert"
                    )
                )
            elif action == "update":
                # 現在のバージョンを取得
                cursor.execute("SELECT version FROM patients WHERE ID = ?", (new_info['ID'],))
                current_version = cursor.fetchone()
                
                if current_version is None:
                    raise ValueError("The specified patient ID does not exist.")
                
                current_version = current_version[0]
                next_version = current_version + 1
                
                # 変更前の情報を保存
                cursor.execute(
                    "INSERT INTO patients_version (ID, シメイ, 生年月日, 性別, 病棟, 個別ID, changed_by, change_date, version, action) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        initial_info['ID'],
                        initial_info['シメイ'],
                        initial_info['生年月日'],
                        initial_info['性別'],
                        initial_info['病棟'],
                        initial_info['個別ID'],
                        self.logged_in_doctor,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        current_version,
                        "before"
                    )
                )
                
                # 変更後の情報を保存
                cursor.execute(
                    "INSERT INTO patients_version (ID, シメイ, 生年月日, 性別, 病棟, 個別ID, changed_by, change_date, version, action) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        new_info['ID'],
                        new_info['シメイ'],
                        new_info['生年月日'],
                        new_info['性別'],
                        new_info['病棟'],
                        new_info['個別ID'],
                        self.logged_in_doctor,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        next_version,
                        "after"
                    )
                )
            
            conn.commit()
            
        except sqlite3.IntegrityError as e:
            conn.rollback()
            messagebox.showerror("エラー", f"データベースの整合性エラー: {e}")
            print("IntegrityError:", e)
        except ValueError as e:
            conn.rollback()
            messagebox.showerror("エラー", f"値エラー: {e}")
            print("ValueError:", e)
        except sqlite3.Error as e:
            conn.rollback()
            messagebox.showerror("エラー", f"登録履歴保存中にエラーが発生しました: {e}")
            print("Error saving registration history:", e)
        finally:
            conn.close()

    
    # 入力情報のクリア
    def clear_patient_info(self):
        self.patient_name_entry.delete(0, tk.END)
        self.year_combobox.set("選択してください")
        self.month_combobox.set("選択してください")
        self.day_combobox.set("選択してください")
        self.gender_var.set("男")
        self.ward_var.set("1")
        self.individual_id_display.config(text="")

    def on_close(self):
        self.parent.show_window()
        self.destroy()


#SQL閲覧
class DatabaseViewer:
    def __init__(self, db_file=None):
        self.db_file = db_file
        self.root = tk.Toplevel()  # Create a new top-level window
        self.root.title("Database Viewer")
        self.create_widgets()

        if not self.db_file:
            self.db_file = filedialog.askopenfilename(
                title="Select SQLite Database",
                filetypes=[("SQLite Database", "*.db"), ("All Files", "*.*")]
            )
        
        if self.db_file:
            self.load_tables()
        else:
            messagebox.showerror("Error", "データベースファイルが選択されていません。")
        
    def create_widgets(self):
        self.frame = tk.Frame(self.root)
        self.frame.pack(padx=10, pady=10, expand=True, fill="both")

        self.table_listbox_frame = tk.Frame(self.frame)
        self.table_listbox_frame.pack(side="left", fill="y", padx=(0, 10))

        self.table_list = tk.StringVar(value=[])
        self.table_listbox = tk.Listbox(self.table_listbox_frame, listvariable=self.table_list, height=10)
        self.table_listbox.pack(side="left", fill="y")
        self.table_listbox.bind("<<ListboxSelect>>", self.on_table_select)

        self.scrollbar_listbox = ttk.Scrollbar(self.table_listbox_frame, orient="vertical", command=self.table_listbox.yview)
        self.scrollbar_listbox.pack(side="right", fill="y")
        self.table_listbox.configure(yscrollcommand=self.scrollbar_listbox.set)

        self.tree_frame = tk.Frame(self.frame)
        self.tree_frame.pack(expand=True, fill="both")

        self.tree = ttk.Treeview(self.tree_frame)
        self.tree.grid(row=0, column=0, sticky="nsew")

        self.scrollbar_y = ttk.Scrollbar(self.tree_frame, orient="vertical", command=self.tree.yview)
        self.scrollbar_y.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=self.scrollbar_y.set)

        self.scrollbar_x = ttk.Scrollbar(self.tree_frame, orient="horizontal", command=self.tree.xview)
        self.scrollbar_x.grid(row=1, column=0, sticky="ew")
        self.tree.configure(xscrollcommand=self.scrollbar_x.set)

        self.tree_frame.grid_rowconfigure(0, weight=1)
        self.tree_frame.grid_columnconfigure(0, weight=1)

    def load_tables(self):
        try:
            conn = sqlite3.connect(self.db_file)
            cursor = conn.cursor()
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table';")
            tables = cursor.fetchall()
            conn.close()

            table_names = [table[0] for table in tables]
            self.table_list.set(table_names)
            if table_names:
                self.table_listbox.select_set(0)
                self.on_table_select(None)  # Display the first table's data by default

        except Exception as e:
            messagebox.showerror("Error", f"データベースからテーブルを読み込めませんでした:\n{e}")

    def on_table_select(self, event):
        selected_indices = self.table_listbox.curselection()
        if selected_indices:
            selected_index = selected_indices[0]
            selected_table = self.table_listbox.get(selected_index)
            self.display_table_data(selected_table)

    def display_table_data(self, table_name):
        try:
            conn = sqlite3.connect(self.db_file)
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name}")
            rows = cursor.fetchall()
            col_names = [description[0] for description in cursor.description]
            conn.close()

            self.show_data(col_names, rows)

        except Exception as e:
            messagebox.showerror("Error", f"テーブルデータの表示に失敗しました:\n{e}")

    def show_data(self, col_names, data):
        # Clear previous data
        self.tree.delete(*self.tree.get_children())
        
        # Configure Treeview
        self.tree["columns"] = col_names
        self.tree["show"] = "headings"
        
        # Set column headings
        for col_name in col_names:
            self.tree.heading(col_name, text=col_name, command=lambda _col=col_name: self.sort_treeview_column(_col, False))
            self.tree.column(col_name, width=100)
        
        # Insert data rows
        for row in data:
            self.tree.insert("", tk.END, values=row)

    def sort_treeview_column(self, col, reverse):
        data = [(self.tree.set(child, col), child) for child in self.tree.get_children("")]
        try:
            data_type = type(data[0][0])
            if data_type == str:
                data.sort(reverse=reverse, key=lambda x: x[0].lower())
            elif data_type in (int, float):
                data.sort(reverse=reverse, key=lambda x: float(x[0]))
            else:
                data.sort(reverse=reverse)
        except ValueError:
            data.sort(reverse=reverse, key=lambda x: x[0])

        for index, (val, child) in enumerate(data):
            self.tree.move(child, "", index)

        self.sort_column = col
        self.sort_reverse = not reverse


    
if __name__ == "__main__":
    login_window = LoginWindow()
    login_window.mainloop()
    
 