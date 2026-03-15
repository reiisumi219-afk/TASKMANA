import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import json
import os
from datetime import datetime, timedelta
from calendar import monthrange
import threading
import time
import winsound

# Outlook連携用
try:
    import win32com.client
    from pywintypes import com_error
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

# Firebase連携用
try:
    import requests
    from firebase_config import FIREBASE_CONFIG
    FIREBASE_AVAILABLE = True
except ImportError:
    FIREBASE_AVAILABLE = False

class TaskManagerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("タスク管理")
        self.root.geometry("650x750")
        
        # 常に最前面に表示
        self.root.attributes('-topmost', True)
        
        # データファイル
        self.data_file = os.path.join(os.path.expanduser("~"), "task_manager_data.json")
        self.tasks = {}
        
        # Firebase関連
        self.firebase_user = None
        self.firebase_token = None
        self.firebase_sync_enabled = False
        self.last_sync_time = None
        
        # 現在の日付
        self.current_date = datetime.now()
        self.selected_date = self.current_date
        
        # 通知チェック用
        self.notification_thread = None
        self.stop_notification = False
        
        # Firebaseログイン確認
        if FIREBASE_AVAILABLE:
            self.check_firebase_login()
        else:
            # ローカルのみで動作
            self.tasks = self.load_tasks()
            self.setup_main_ui()
    
    def check_firebase_login(self):
        """Firebaseログイン状態を確認"""
        # 保存されたユーザー情報を確認
        user_file = os.path.join(os.path.expanduser("~"), ".task_manager_user.json")
        
        if os.path.exists(user_file):
            try:
                with open(user_file, 'r') as f:
                    user_data = json.load(f)
                    self.firebase_user = user_data.get('email')
                    self.firebase_token = user_data.get('token')
                    
                    # トークンの有効性を確認
                    if self.verify_firebase_token():
                        self.firebase_sync_enabled = True
                        self.load_from_firebase()
                        self.setup_main_ui()
                        self.start_firebase_sync()
                        return
            except:
                pass
        
        # ログインが必要
        self.show_firebase_login()
    
    def show_firebase_login(self):
        """Firebaseログイン画面"""
        login_window = tk.Toplevel(self.root)
        login_window.title("クラウド同期ログイン")
        login_window.geometry("400x350")
        login_window.transient(self.root)
        login_window.grab_set()
        
        # ウィンドウを中央に配置
        login_window.update_idletasks()
        x = (login_window.winfo_screenwidth() // 2) - (login_window.winfo_width() // 2)
        y = (login_window.winfo_screenheight() // 2) - (login_window.winfo_height() // 2)
        login_window.geometry(f"+{x}+{y}")
        
        ttk.Label(login_window, text="☁️ クラウド同期", 
                 font=("", 14, "bold")).pack(pady=20)
        
        ttk.Label(login_window, text="複数デバイス間でデータを同期できます").pack()
        
        # メールアドレス
        ttk.Label(login_window, text="メールアドレス:").pack(anchor=tk.W, padx=40, pady=(20, 0))
        email_entry = ttk.Entry(login_window, width=30)
        email_entry.pack(padx=40, pady=5)
        
        # パスワード
        ttk.Label(login_window, text="パスワード:").pack(anchor=tk.W, padx=40, pady=(10, 0))
        password_entry = ttk.Entry(login_window, width=30, show="*")
        password_entry.pack(padx=40, pady=5)
        
        # 状態ラベル
        status_label = ttk.Label(login_window, text="", foreground="red")
        status_label.pack(pady=10)
        
        def do_login():
            email = email_entry.get().strip()
            password = password_entry.get().strip()
            
            if not email or not password:
                status_label.config(text="メールアドレスとパスワードを入力してください")
                return
            
            status_label.config(text="ログイン中...", foreground="blue")
            login_window.update()
            
            success, token, message = self.firebase_login(email, password)
            
            if success:
                self.firebase_user = email
                self.firebase_token = token
                self.firebase_sync_enabled = True
                
                # ユーザー情報を保存
                user_file = os.path.join(os.path.expanduser("~"), ".task_manager_user.json")
                with open(user_file, 'w') as f:
                    json.dump({'email': email, 'token': token}, f)
                
                login_window.destroy()
                self.load_from_firebase()
                self.setup_main_ui()
                self.start_firebase_sync()
                messagebox.showinfo("成功", "クラウド同期が有効になりました")
            else:
                status_label.config(text=message, foreground="red")
        
        def do_register():
            email = email_entry.get().strip()
            password = password_entry.get().strip()
            
            if not email or not password:
                status_label.config(text="メールアドレスとパスワードを入力してください")
                return
            
            if len(password) < 6:
                status_label.config(text="パスワードは6文字以上にしてください")
                return
            
            status_label.config(text="アカウント作成中...", foreground="blue")
            login_window.update()
            
            success, token, message = self.firebase_register(email, password)
            
            if success:
                self.firebase_user = email
                self.firebase_token = token
                self.firebase_sync_enabled = True
                
                # ユーザー情報を保存
                user_file = os.path.join(os.path.expanduser("~"), ".task_manager_user.json")
                with open(user_file, 'w') as f:
                    json.dump({'email': email, 'token': token}, f)
                
                # 初期データをアップロード
                self.tasks = self.load_tasks()
                self.save_to_firebase()
                
                login_window.destroy()
                self.setup_main_ui()
                self.start_firebase_sync()
                messagebox.showinfo("成功", "アカウントを作成しました\nクラウド同期が有効です")
            else:
                status_label.config(text=message, foreground="red")
        
        def skip_login():
            self.firebase_sync_enabled = False
            self.tasks = self.load_tasks()
            login_window.destroy()
            self.setup_main_ui()
        
        # ボタン
        button_frame = ttk.Frame(login_window)
        button_frame.pack(pady=20)
        
        ttk.Button(button_frame, text="ログイン", command=do_login).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="新規登録", command=do_register).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="スキップ（ローカルのみ）", 
                  command=skip_login).pack(side=tk.LEFT, padx=5)
    
    def firebase_login(self, email, password):
        """Firebaseにログイン"""
        try:
            url = f"https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key={FIREBASE_CONFIG['apiKey']}"
            data = {
                "email": email,
                "password": password,
                "returnSecureToken": True
            }
            response = requests.post(url, json=data)
            result = response.json()
            
            if 'idToken' in result:
                return True, result['idToken'], "ログイン成功"
            else:
                error_message = result.get('error', {}).get('message', '不明なエラー')
                if 'INVALID_PASSWORD' in error_message:
                    return False, None, "パスワードが間違っています"
                elif 'EMAIL_NOT_FOUND' in error_message:
                    return False, None, "このメールアドレスは登録されていません"
                else:
                    return False, None, f"エラー: {error_message}"
        except Exception as e:
            return False, None, f"接続エラー: {str(e)}"
    
    def firebase_register(self, email, password):
        """Firebaseに新規登録"""
        try:
            url = f"https://identitytoolkit.googleapis.com/v1/accounts:signUp?key={FIREBASE_CONFIG['apiKey']}"
            data = {
                "email": email,
                "password": password,
                "returnSecureToken": True
            }
            response = requests.post(url, json=data)
            result = response.json()
            
            if 'idToken' in result:
                return True, result['idToken'], "登録成功"
            else:
                error_message = result.get('error', {}).get('message', '不明なエラー')
                if 'EMAIL_EXISTS' in error_message:
                    return False, None, "このメールアドレスは既に登録されています"
                else:
                    return False, None, f"エラー: {error_message}"
        except Exception as e:
            return False, None, f"接続エラー: {str(e)}"
    
    def verify_firebase_token(self):
        """Firebaseトークンの有効性を確認"""
        try:
            url = f"https://identitytoolkit.googleapis.com/v1/accounts:lookup?key={FIREBASE_CONFIG['apiKey']}"
            data = {"idToken": self.firebase_token}
            response = requests.post(url, json=data)
            return 'users' in response.json()
        except:
            return False
    
    def load_from_firebase(self):
        """Firebaseからデータを読み込み"""
        if not self.firebase_sync_enabled or not self.firebase_token:
            self.tasks = self.load_tasks()
            return
        
        try:
            # ユーザーIDを取得
            user_id = self.get_firebase_user_id()
            if not user_id:
                self.tasks = self.load_tasks()
                return
            
            # Realtime Databaseからデータ取得
            url = f"{FIREBASE_CONFIG['databaseURL']}/users/{user_id}/tasks.json?auth={self.firebase_token}"
            response = requests.get(url)
            
            if response.status_code == 200:
                data = response.json()
                if data:
                    self.tasks = data
                    # ローカルにもバックアップ
                    self.save_tasks()
                    self.last_sync_time = datetime.now()
                    return
            
            # Firebaseにデータがない場合はローカルを使用
            self.tasks = self.load_tasks()
            if self.tasks:
                # ローカルデータをFirebaseにアップロード
                self.save_to_firebase()
                
        except Exception as e:
            print(f"Firebase読み込みエラー: {e}")
            self.tasks = self.load_tasks()
    
    def save_to_firebase(self):
        """Firebaseにデータを保存"""
        if not self.firebase_sync_enabled or not self.firebase_token:
            return
        
        try:
            user_id = self.get_firebase_user_id()
            if not user_id:
                return
            
            url = f"{FIREBASE_CONFIG['databaseURL']}/users/{user_id}/tasks.json?auth={self.firebase_token}"
            response = requests.put(url, json=self.tasks)
            
            if response.status_code == 200:
                self.last_sync_time = datetime.now()
                return True
            return False
        except Exception as e:
            print(f"Firebase保存エラー: {e}")
            return False
    
    def get_firebase_user_id(self):
        """FirebaseユーザーIDを取得"""
        try:
            url = f"https://identitytoolkit.googleapis.com/v1/accounts:lookup?key={FIREBASE_CONFIG['apiKey']}"
            data = {"idToken": self.firebase_token}
            response = requests.post(url, json=data)
            result = response.json()
            
            if 'users' in result and len(result['users']) > 0:
                return result['users'][0]['localId']
            return None
        except:
            return None
    
    def start_firebase_sync(self):
        """Firebase自動同期を開始"""
        if not self.firebase_sync_enabled:
            return
        
        def sync_loop():
            while self.firebase_sync_enabled and not self.stop_notification:
                try:
                    # 5分ごとに同期
                    time.sleep(300)
                    if self.firebase_sync_enabled:
                        # 最新データを取得
                        self.load_from_firebase()
                        # UIを更新
                        self.root.after(0, self.refresh_display)
                except Exception as e:
                    print(f"自動同期エラー: {e}")
        
        sync_thread = threading.Thread(target=sync_loop, daemon=True)
        sync_thread.start()
    
    def setup_main_ui(self):
        
        # 表示更新
        self.refresh_display()
        
        # 通知スレッド開始
        self.start_notification_thread()
        
        # 起動時に自動出勤記録（確認あり）
        self.auto_checkin_on_startup()
        
        # ウィンドウを閉じる時の処理
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
    
    def setup_main_ui(self):
        # タブコントロール
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 5つのタブを作成
        self.today_frame = ttk.Frame(self.notebook)
        self.weekly_frame = ttk.Frame(self.notebook)
        self.calendar_frame = ttk.Frame(self.notebook)
        self.attendance_frame = ttk.Frame(self.notebook)
        self.notification_frame = ttk.Frame(self.notebook)
        
        self.notebook.add(self.today_frame, text="📋 今日のタスク")
        self.notebook.add(self.weekly_frame, text="📅 曜日別業務")
        self.notebook.add(self.calendar_frame, text="🗓️ カレンダー")
        self.notebook.add(self.attendance_frame, text="🕐 出退勤")
        self.notebook.add(self.notification_frame, text="⏰ 時間通知")
        
        # 各タブのUI構築
        self.setup_today_tab()
        self.setup_weekly_tab()
        self.setup_calendar_tab()
        self.setup_attendance_tab()
        self.setup_notification_tab()
        
        # 最前面表示切り替え
        control_frame = ttk.Frame(self.root)
        control_frame.pack(fill=tk.X, padx=10, pady=5)
        
        self.topmost_var = tk.BooleanVar(value=True)
        topmost_check = ttk.Checkbutton(control_frame, text="常に最前面に表示", 
                                       variable=self.topmost_var, 
                                       command=self.toggle_topmost)
        topmost_check.pack(side=tk.LEFT)
        
        # Firebase同期状態表示
        if self.firebase_sync_enabled:
            sync_status = ttk.Label(control_frame, text=f"☁️ 同期中: {self.firebase_user}", 
                                   foreground="green")
            sync_status.pack(side=tk.RIGHT, padx=5)
        elif FIREBASE_AVAILABLE:
            sync_status = ttk.Label(control_frame, text="☁️ オフライン", 
                                   foreground="gray")
            sync_status.pack(side=tk.RIGHT, padx=5)
        
        # Outlook連携状態表示
        if not OUTLOOK_AVAILABLE:
            outlook_status = ttk.Label(control_frame, text="📧 Outlook連携: 無効", 
                                      foreground="gray")
            outlook_status.pack(side=tk.RIGHT, padx=5)
        else:
            outlook_status = ttk.Label(control_frame, text="📧 Outlook連携: 有効", 
                                      foreground="green")
            outlook_status.pack(side=tk.RIGHT, padx=5)
    
    def setup_today_tab(self):
        """今日のタスクタブ"""
        main_frame = ttk.Frame(self.today_frame, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 日付表示
        self.today_label = ttk.Label(main_frame, text="", font=("", 12, "bold"))
        self.today_label.pack(pady=(0, 10))
        
        # 入力フレーム
        input_frame = ttk.Frame(main_frame)
        input_frame.pack(fill=tk.X, pady=(0, 5))
        
        self.today_entry = ttk.Entry(input_frame, width=40)
        self.today_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.today_entry.bind('<Return>', lambda e: self.add_today_task())
        
        add_button = ttk.Button(input_frame, text="追加", command=self.add_today_task)
        add_button.pack(side=tk.LEFT)
        
        # 一括追加ボタン
        bulk_button = ttk.Button(input_frame, text="一括追加", command=self.show_bulk_add_dialog)
        bulk_button.pack(side=tk.LEFT, padx=(5, 0))
        
        # タスクリスト
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.today_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, 
                                        selectmode=tk.SINGLE, height=12)
        self.today_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.today_listbox.yview)
        
        self.today_listbox.bind('<Double-Button-1>', lambda e: self.toggle_today_task())
        
        # ボタン
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=(10, 0))
        
        ttk.Button(button_frame, text="完了/未完了", command=self.toggle_today_task).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="メモ", command=self.edit_today_memo).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="削除", command=self.delete_today_task).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="カレンダーに追加", command=self.copy_today_to_calendar).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="出力", command=self.export_today_tasks).pack(side=tk.LEFT, padx=2)
    
    def setup_weekly_tab(self):
        """曜日別業務タブ - 週表示"""
        main_frame = ttk.Frame(self.weekly_frame, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        ttk.Label(main_frame, text="週間業務スケジュール", 
                 font=("", 12, "bold")).pack(pady=(0, 10))
        
        # 週表示コンテナ
        week_container = ttk.Frame(main_frame)
        week_container.pack(fill=tk.BOTH, expand=True)
        
        # 曜日ラベルと各曜日のフレーム
        weekdays = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日"]
        weekday_short = ["月", "火", "水", "木", "金", "土", "日"]
        
        self.weekly_frames = {}
        self.weekly_listboxes = {}
        
        for i, (weekday, short) in enumerate(zip(weekdays, weekday_short)):
            # 各曜日の列
            day_frame = ttk.Frame(week_container)
            day_frame.grid(row=0, column=i, sticky=(tk.N, tk.S, tk.W, tk.E), padx=2)
            
            # 曜日ヘッダー
            header_color = "lightblue" if datetime.now().weekday() == i else "lightgray"
            header = tk.Label(day_frame, text=short, font=("", 10, "bold"), 
                            bg=header_color, relief=tk.RAISED, height=2)
            header.pack(fill=tk.X)
            
            # タスクリスト
            list_frame = ttk.Frame(day_frame)
            list_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
            
            scrollbar = ttk.Scrollbar(list_frame)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
            
            listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set,
                               selectmode=tk.SINGLE, font=("", 9), width=15)
            listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scrollbar.config(command=listbox.yview)
            
            # ダブルクリックで編集
            listbox.bind('<Double-Button-1>', 
                        lambda e, w=weekday: self.edit_weekly_task_time(w))
            
            self.weekly_frames[weekday] = day_frame
            self.weekly_listboxes[weekday] = listbox
            
            # グリッドの重み設定
            week_container.columnconfigure(i, weight=1)
        
        week_container.rowconfigure(0, weight=1)
        
        # 操作パネル
        control_panel = ttk.LabelFrame(main_frame, text="業務の追加・編集", padding="10")
        control_panel.pack(fill=tk.X, pady=(10, 0))
        
        # 曜日選択
        select_frame = ttk.Frame(control_panel)
        select_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(select_frame, text="曜日:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.weekday_var = tk.StringVar(value="月曜日")
        self.weekday_combo = ttk.Combobox(select_frame, textvariable=self.weekday_var, 
                                         values=weekdays, state="readonly", width=10)
        self.weekday_combo.pack(side=tk.LEFT, padx=(0, 10))
        self.weekday_combo.bind('<<ComboboxSelected>>', lambda e: self.refresh_weekly_display())
        
        # 時刻入力
        ttk.Label(select_frame, text="時刻:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.weekly_hour = tk.StringVar(value="09")
        self.weekly_minute = tk.StringVar(value="00")
        
        ttk.Spinbox(select_frame, from_=0, to=23, textvariable=self.weekly_hour, 
                   width=4, format="%02.0f").pack(side=tk.LEFT)
        ttk.Label(select_frame, text=":").pack(side=tk.LEFT, padx=2)
        ttk.Spinbox(select_frame, from_=0, to=59, textvariable=self.weekly_minute, 
                   width=4, format="%02.0f").pack(side=tk.LEFT, padx=(0, 10))
        
        # 業務名入力
        ttk.Label(select_frame, text="業務:").pack(side=tk.LEFT, padx=(0, 5))
        self.weekly_entry = ttk.Entry(select_frame, width=25)
        self.weekly_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.weekly_entry.bind('<Return>', lambda e: self.add_weekly_task_with_time())
        
        # ボタン
        button_frame = ttk.Frame(control_panel)
        button_frame.pack(fill=tk.X, pady=(5, 0))
        
        ttk.Button(button_frame, text="追加", command=self.add_weekly_task_with_time).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="一括追加", command=self.show_weekly_bulk_add_dialog).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="メモ", command=self.edit_weekly_memo_new).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="削除", command=self.delete_weekly_task_new).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="出力", command=self.export_weekly_tasks).pack(side=tk.LEFT, padx=2)
    
    def setup_calendar_tab(self):
        """カレンダータブ"""
        main_frame = ttk.Frame(self.calendar_frame, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 月選択
        nav_frame = ttk.Frame(main_frame)
        nav_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(nav_frame, text="◀", command=self.prev_month, width=3).pack(side=tk.LEFT, padx=2)
        self.month_label = ttk.Label(nav_frame, text="", font=("", 11, "bold"))
        self.month_label.pack(side=tk.LEFT, expand=True)
        ttk.Button(nav_frame, text="▶", command=self.next_month, width=3).pack(side=tk.RIGHT, padx=2)
        ttk.Button(nav_frame, text="今日", command=self.go_to_today, width=5).pack(side=tk.RIGHT, padx=2)
        
        # Outlook同期ボタン
        if OUTLOOK_AVAILABLE:
            ttk.Button(nav_frame, text="📧 Outlook同期", command=self.sync_from_outlook, 
                      width=15).pack(side=tk.RIGHT, padx=2)
        
        # カレンダーグリッド
        calendar_container = ttk.Frame(main_frame)
        calendar_container.pack(fill=tk.BOTH, expand=True)
        
        # 曜日ヘッダー
        weekday_frame = ttk.Frame(calendar_container)
        weekday_frame.pack(fill=tk.X)
        
        weekday_labels = ["月", "火", "水", "木", "金", "土", "日"]
        for i, day in enumerate(weekday_labels):
            label = ttk.Label(weekday_frame, text=day, width=8, anchor=tk.CENTER, 
                            font=("", 9, "bold"))
            label.grid(row=0, column=i, padx=1, pady=1)
        
        # 日付グリッド
        self.calendar_buttons = []
        dates_frame = ttk.Frame(calendar_container)
        dates_frame.pack(fill=tk.BOTH, expand=True)
        
        for i in range(6):  # 最大6週
            row_buttons = []
            for j in range(7):  # 7日
                btn = tk.Button(dates_frame, text="", width=8, height=2, 
                              command=lambda r=i, c=j: self.select_date(r, c))
                btn.grid(row=i, column=j, padx=1, pady=1, sticky=(tk.W, tk.E, tk.N, tk.S))
                row_buttons.append(btn)
            self.calendar_buttons.append(row_buttons)
        
        # 選択日のタスク
        task_frame = ttk.LabelFrame(main_frame, text="選択日のタスク", padding="5")
        task_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        
        # 入力
        input_frame = ttk.Frame(task_frame)
        input_frame.pack(fill=tk.X, pady=(0, 5))
        
        self.calendar_entry = ttk.Entry(input_frame, width=25)
        self.calendar_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.calendar_entry.bind('<Return>', lambda e: self.add_calendar_task())
        
        ttk.Button(input_frame, text="追加", command=self.add_calendar_task).pack(side=tk.LEFT)
        ttk.Button(input_frame, text="一括追加", command=self.show_calendar_bulk_add_dialog).pack(side=tk.LEFT, padx=(5, 0))
        
        # リスト
        list_frame = ttk.Frame(task_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.calendar_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, 
                                          selectmode=tk.SINGLE, height=6)
        self.calendar_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.calendar_listbox.yview)
        
        self.calendar_listbox.bind('<Double-Button-1>', lambda e: self.toggle_calendar_task())
        
        # ボタン
        button_frame = ttk.Frame(task_frame)
        button_frame.pack(pady=(5, 0))
        
        ttk.Button(button_frame, text="完了/未完了", command=self.toggle_calendar_task).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="メモ", command=self.edit_calendar_memo).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="削除", command=self.delete_calendar_task).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="出力", command=self.export_calendar_tasks).pack(side=tk.LEFT, padx=2)
    
    def setup_attendance_tab(self):
        """出退勤記録タブ"""
        main_frame = ttk.Frame(self.attendance_frame, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 今日の日付
        today = datetime.now()
        date_str = f"{today.year}年{today.month}月{today.day}日 ({['月', '火', '水', '木', '金', '土', '日'][today.weekday()]})"
        
        ttk.Label(main_frame, text=date_str, font=("", 12, "bold")).pack(pady=(0, 15))
        
        # 出勤記録フレーム
        clock_frame = ttk.LabelFrame(main_frame, text="今日の記録", padding="15")
        clock_frame.pack(fill=tk.X, pady=(0, 15))
        
        # 出勤時刻
        checkin_frame = ttk.Frame(clock_frame)
        checkin_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(checkin_frame, text="出勤:", font=("", 11)).pack(side=tk.LEFT, padx=(0, 10))
        self.checkin_label = ttk.Label(checkin_frame, text="未記録", font=("", 11, "bold"), foreground="gray")
        self.checkin_label.pack(side=tk.LEFT, padx=(0, 10))
        
        self.checkin_button = ttk.Button(checkin_frame, text="出勤を記録", command=self.record_checkin)
        self.checkin_button.pack(side=tk.LEFT)
        
        # 退勤時刻
        checkout_frame = ttk.Frame(clock_frame)
        checkout_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(checkout_frame, text="退勤:", font=("", 11)).pack(side=tk.LEFT, padx=(0, 10))
        self.checkout_label = ttk.Label(checkout_frame, text="未記録", font=("", 11, "bold"), foreground="gray")
        self.checkout_label.pack(side=tk.LEFT, padx=(0, 10))
        
        self.checkout_button = ttk.Button(checkout_frame, text="退勤を記録", command=self.record_checkout)
        self.checkout_button.pack(side=tk.LEFT)
        
        # 勤務時間
        worktime_frame = ttk.Frame(clock_frame)
        worktime_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(worktime_frame, text="勤務時間:", font=("", 11)).pack(side=tk.LEFT, padx=(0, 10))
        self.worktime_label = ttk.Label(worktime_frame, text="--:--", font=("", 11, "bold"), foreground="blue")
        self.worktime_label.pack(side=tk.LEFT)
        
        # 手動入力フレーム
        manual_frame = ttk.LabelFrame(main_frame, text="手動で時刻を設定", padding="15")
        manual_frame.pack(fill=tk.X, pady=(0, 15))
        
        # 出勤時刻設定
        manual_in_frame = ttk.Frame(manual_frame)
        manual_in_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(manual_in_frame, text="出勤:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.manual_in_hour = tk.StringVar(value="09")
        self.manual_in_minute = tk.StringVar(value="00")
        
        ttk.Spinbox(manual_in_frame, from_=0, to=23, textvariable=self.manual_in_hour, 
                   width=5, format="%02.0f").pack(side=tk.LEFT)
        ttk.Label(manual_in_frame, text=":").pack(side=tk.LEFT, padx=2)
        ttk.Spinbox(manual_in_frame, from_=0, to=59, textvariable=self.manual_in_minute, 
                   width=5, format="%02.0f").pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(manual_in_frame, text="設定", command=self.set_manual_checkin).pack(side=tk.LEFT)
        
        # 退勤時刻設定
        manual_out_frame = ttk.Frame(manual_frame)
        manual_out_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(manual_out_frame, text="退勤:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.manual_out_hour = tk.StringVar(value="18")
        self.manual_out_minute = tk.StringVar(value="00")
        
        ttk.Spinbox(manual_out_frame, from_=0, to=23, textvariable=self.manual_out_hour, 
                   width=5, format="%02.0f").pack(side=tk.LEFT)
        ttk.Label(manual_out_frame, text=":").pack(side=tk.LEFT, padx=2)
        ttk.Spinbox(manual_out_frame, from_=0, to=59, textvariable=self.manual_out_minute, 
                   width=5, format="%02.0f").pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(manual_out_frame, text="設定", command=self.set_manual_checkout).pack(side=tk.LEFT)
        
        # 履歴リスト
        history_frame = ttk.LabelFrame(main_frame, text="勤怠履歴（直近30日）", padding="10")
        history_frame.pack(fill=tk.BOTH, expand=True)
        
        # スクロールバー付きリスト
        list_container = ttk.Frame(history_frame)
        list_container.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(list_container)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.attendance_listbox = tk.Listbox(list_container, yscrollcommand=scrollbar.set, 
                                             selectmode=tk.SINGLE, height=10, font=("", 9))
        self.attendance_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.attendance_listbox.yview)
        
        # 削除ボタン
        button_frame = ttk.Frame(history_frame)
        button_frame.pack(pady=(10, 0))
        ttk.Button(button_frame, text="選択した記録を削除", command=self.delete_attendance_record).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="出力", command=self.export_attendance).pack(side=tk.LEFT, padx=2)
        
        # 初期表示
        self.refresh_attendance_display()
    
    def record_checkin(self):
        """出勤を記録"""
        now = datetime.now()
        date_key = now.strftime("%Y-%m-%d")
        time_str = now.strftime("%H:%M")
        
        if "attendance" not in self.tasks:
            self.tasks["attendance"] = {}
        
        if date_key not in self.tasks["attendance"]:
            self.tasks["attendance"][date_key] = {}
        
        self.tasks["attendance"][date_key]["checkin"] = time_str
        self.save_tasks()
        self.refresh_attendance_display()
        messagebox.showinfo("記録完了", f"出勤時刻を記録しました: {time_str}")
    
    def record_checkout(self):
        """退勤を記録"""
        now = datetime.now()
        date_key = now.strftime("%Y-%m-%d")
        time_str = now.strftime("%H:%M")
        
        if "attendance" not in self.tasks:
            self.tasks["attendance"] = {}
        
        if date_key not in self.tasks["attendance"]:
            self.tasks["attendance"][date_key] = {}
        
        self.tasks["attendance"][date_key]["checkout"] = time_str
        self.save_tasks()
        self.refresh_attendance_display()
        messagebox.showinfo("記録完了", f"退勤時刻を記録しました: {time_str}")
    
    def set_manual_checkin(self):
        """手動で出勤時刻を設定"""
        hour = self.manual_in_hour.get()
        minute = self.manual_in_minute.get()
        time_str = f"{hour}:{minute}"
        
        date_key = datetime.now().strftime("%Y-%m-%d")
        
        if "attendance" not in self.tasks:
            self.tasks["attendance"] = {}
        
        if date_key not in self.tasks["attendance"]:
            self.tasks["attendance"][date_key] = {}
        
        self.tasks["attendance"][date_key]["checkin"] = time_str
        self.save_tasks()
        self.refresh_attendance_display()
        messagebox.showinfo("設定完了", f"出勤時刻を設定しました: {time_str}")
    
    def set_manual_checkout(self):
        """手動で退勤時刻を設定"""
        hour = self.manual_out_hour.get()
        minute = self.manual_out_minute.get()
        time_str = f"{hour}:{minute}"
        
        date_key = datetime.now().strftime("%Y-%m-%d")
        
        if "attendance" not in self.tasks:
            self.tasks["attendance"] = {}
        
        if date_key not in self.tasks["attendance"]:
            self.tasks["attendance"][date_key] = {}
        
        self.tasks["attendance"][date_key]["checkout"] = time_str
        self.save_tasks()
        self.refresh_attendance_display()
        messagebox.showinfo("設定完了", f"退勤時刻を設定しました: {time_str}")
    
    def calculate_work_hours(self, checkin_str, checkout_str):
        """勤務時間を計算"""
        try:
            checkin = datetime.strptime(checkin_str, "%H:%M")
            checkout = datetime.strptime(checkout_str, "%H:%M")
            
            # 日をまたぐ場合
            if checkout < checkin:
                checkout += timedelta(days=1)
            
            diff = checkout - checkin
            hours = int(diff.total_seconds() // 3600)
            minutes = int((diff.total_seconds() % 3600) // 60)
            
            return f"{hours}時間{minutes:02d}分"
        except:
            return "--:--"
    
    def refresh_attendance_display(self):
        """出退勤表示を更新"""
        date_key = datetime.now().strftime("%Y-%m-%d")
        
        checkin_time = "未記録"
        checkout_time = "未記録"
        work_time = "--:--"
        
        if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
            record = self.tasks["attendance"][date_key]
            
            if "checkin" in record:
                checkin_time = record["checkin"]
                self.checkin_label.config(text=checkin_time, foreground="green")
            else:
                self.checkin_label.config(text="未記録", foreground="gray")
            
            if "checkout" in record:
                checkout_time = record["checkout"]
                self.checkout_label.config(text=checkout_time, foreground="red")
            else:
                self.checkout_label.config(text="未記録", foreground="gray")
            
            if "checkin" in record and "checkout" in record:
                work_time = self.calculate_work_hours(record["checkin"], record["checkout"])
                self.worktime_label.config(text=work_time)
        else:
            self.checkin_label.config(text="未記録", foreground="gray")
            self.checkout_label.config(text="未記録", foreground="gray")
            self.worktime_label.config(text="--:--")
        
        # 履歴リストを更新
        self.refresh_attendance_list()
    
    def refresh_attendance_list(self):
        """勤怠履歴リストを更新"""
        self.attendance_listbox.delete(0, tk.END)
        
        if "attendance" not in self.tasks:
            return
        
        # 日付でソート（新しい順）
        sorted_dates = sorted(self.tasks["attendance"].keys(), reverse=True)
        
        # 直近30日分のみ表示
        for date_key in sorted_dates[:30]:
            record = self.tasks["attendance"][date_key]
            date_obj = datetime.strptime(date_key, "%Y-%m-%d")
            date_display = f"{date_obj.month:02d}/{date_obj.day:02d}({['月', '火', '水', '木', '金', '土', '日'][date_obj.weekday()]})"
            
            checkin = record.get("checkin", "--:--")
            checkout = record.get("checkout", "--:--")
            
            work_time = "--:--"
            if "checkin" in record and "checkout" in record:
                work_time = self.calculate_work_hours(record["checkin"], record["checkout"])
            
            display = f"{date_display}  出勤:{checkin}  退勤:{checkout}  勤務:{work_time}"
            self.attendance_listbox.insert(tk.END, display)
    
    def delete_attendance_record(self):
        """選択した勤怠記録を削除"""
        selection = self.attendance_listbox.curselection()
        if not selection:
            messagebox.showwarning("警告", "削除する記録を選択してください")
            return
        
        if "attendance" not in self.tasks:
            return
        
        # 選択されたインデックスから日付を特定
        sorted_dates = sorted(self.tasks["attendance"].keys(), reverse=True)
        index = selection[0]
        
        if index < len(sorted_dates):
            date_key = sorted_dates[index]
            if messagebox.askyesno("確認", f"{date_key}の記録を削除しますか？"):
                del self.tasks["attendance"][date_key]
                self.save_tasks()
                self.refresh_attendance_display()
    
    def copy_today_to_calendar(self):
        """今日のタスクをカレンダーに追加"""
        if "today_tasks" not in self.tasks or not self.tasks["today_tasks"]:
            messagebox.showinfo("情報", "今日のタスクがありません")
            return
        
        today = datetime.now()
        date_key = today.strftime("%Y-%m-%d")
        
        if "calendar_tasks" not in self.tasks:
            self.tasks["calendar_tasks"] = {}
        
        if date_key not in self.tasks["calendar_tasks"]:
            self.tasks["calendar_tasks"][date_key] = []
        
        # 重複チェック用
        existing_texts = [task["text"] for task in self.tasks["calendar_tasks"][date_key]]
        
        added_count = 0
        for task in self.tasks["today_tasks"]:
            if task["text"] not in existing_texts:
                self.tasks["calendar_tasks"][date_key].append({
                    "text": task["text"],
                    "completed": task["completed"]
                })
                added_count += 1
        
        if added_count > 0:
            self.save_tasks()
            self.draw_calendar()
            messagebox.showinfo("完了", f"{added_count}件のタスクをカレンダーに追加しました")
        else:
            messagebox.showinfo("情報", "すべてのタスクはすでにカレンダーに存在します")
    
    def setup_notification_tab(self):
        """時間通知タブ"""
        main_frame = ttk.Frame(self.notification_frame, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 説明
        ttk.Label(main_frame, text="指定した時刻に通知を表示します", 
                 font=("", 10, "bold")).pack(pady=(0, 10))
        
        # 通知追加フレーム
        add_frame = ttk.LabelFrame(main_frame, text="新しい通知", padding="10")
        add_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 時間入力
        time_frame = ttk.Frame(add_frame)
        time_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(time_frame, text="時刻:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.hour_var = tk.StringVar(value="09")
        self.minute_var = tk.StringVar(value="00")
        
        hour_spin = ttk.Spinbox(time_frame, from_=0, to=23, textvariable=self.hour_var, 
                               width=5, format="%02.0f")
        hour_spin.pack(side=tk.LEFT)
        ttk.Label(time_frame, text=":").pack(side=tk.LEFT, padx=2)
        minute_spin = ttk.Spinbox(time_frame, from_=0, to=59, textvariable=self.minute_var, 
                                 width=5, format="%02.0f")
        minute_spin.pack(side=tk.LEFT)
        
        # メッセージ入力
        msg_frame = ttk.Frame(add_frame)
        msg_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Label(msg_frame, text="メッセージ:").pack(side=tk.LEFT, padx=(0, 5))
        self.notification_entry = ttk.Entry(msg_frame, width=30)
        self.notification_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        self.notification_entry.bind('<Return>', lambda e: self.add_notification())
        
        ttk.Button(msg_frame, text="追加", command=self.add_notification).pack(side=tk.LEFT)
        
        # 曜日選択
        day_frame = ttk.Frame(add_frame)
        day_frame.pack(fill=tk.X)
        
        ttk.Label(day_frame, text="繰り返し:").pack(side=tk.LEFT, padx=(0, 5))
        
        self.repeat_vars = {}
        days = [("月", "mon"), ("火", "tue"), ("水", "wed"), ("木", "thu"), 
                ("金", "fri"), ("土", "sat"), ("日", "sun"), ("毎日", "daily")]
        
        for day_name, day_key in days:
            var = tk.BooleanVar(value=False)
            self.repeat_vars[day_key] = var
            cb = ttk.Checkbutton(day_frame, text=day_name, variable=var)
            cb.pack(side=tk.LEFT, padx=2)
        
        # 通知リスト
        list_frame = ttk.LabelFrame(main_frame, text="登録済み通知", padding="5")
        list_frame.pack(fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.notification_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, 
                                              selectmode=tk.SINGLE, height=10)
        self.notification_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.notification_listbox.yview)
        
        # ボタン
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(pady=(10, 0))
        
        ttk.Button(button_frame, text="削除", command=self.delete_notification).pack(side=tk.LEFT, padx=2)
        ttk.Button(button_frame, text="テスト通知", command=self.test_notification).pack(side=tk.LEFT, padx=2)
    
    def show_bulk_add_dialog(self):
        """今日のタスク一括追加ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("タスク一括追加")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        ttk.Label(dialog, text="1行に1つのタスクを入力してください", 
                 font=("", 10)).pack(pady=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        def add_tasks():
            content = text_area.get("1.0", tk.END).strip()
            if content:
                lines = [line.strip() for line in content.split('\n') if line.strip()]
                if "today_tasks" not in self.tasks:
                    self.tasks["today_tasks"] = []
                for line in lines:
                    self.tasks["today_tasks"].append({"text": line, "completed": False})
                self.refresh_today_list()
                self.save_tasks()
                dialog.destroy()
                messagebox.showinfo("完了", f"{len(lines)}件のタスクを追加しました")
        
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="追加", command=add_tasks).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def show_weekly_bulk_add_dialog(self):
        """曜日別業務一括追加ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("曜日別業務一括追加")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        ttk.Label(dialog, text="1行に1つの業務を入力してください", 
                 font=("", 10)).pack(pady=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        def add_tasks():
            content = text_area.get("1.0", tk.END).strip()
            if content:
                weekday = self.weekday_var.get()
                lines = [line.strip() for line in content.split('\n') if line.strip()]
                if "weekly_tasks" not in self.tasks:
                    self.tasks["weekly_tasks"] = {}
                if weekday not in self.tasks["weekly_tasks"]:
                    self.tasks["weekly_tasks"][weekday] = []
                self.tasks["weekly_tasks"][weekday].extend(lines)
                self.refresh_weekly_list()
                self.save_tasks()
                dialog.destroy()
                messagebox.showinfo("完了", f"{len(lines)}件の業務を追加しました")
        
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="追加", command=add_tasks).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def show_calendar_bulk_add_dialog(self):
        """カレンダータスク一括追加ダイアログ"""
        dialog = tk.Toplevel(self.root)
        dialog.title("タスク一括追加")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        ttk.Label(dialog, text="1行に1つのタスクを入力してください", 
                 font=("", 10)).pack(pady=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        def add_tasks():
            content = text_area.get("1.0", tk.END).strip()
            if content:
                date_key = self.selected_date.strftime("%Y-%m-%d")
                lines = [line.strip() for line in content.split('\n') if line.strip()]
                if "calendar_tasks" not in self.tasks:
                    self.tasks["calendar_tasks"] = {}
                if date_key not in self.tasks["calendar_tasks"]:
                    self.tasks["calendar_tasks"][date_key] = []
                for line in lines:
                    self.tasks["calendar_tasks"][date_key].append({"text": line, "completed": False})
                self.refresh_calendar_tasks()
                self.draw_calendar()
                self.save_tasks()
                dialog.destroy()
                messagebox.showinfo("完了", f"{len(lines)}件のタスクを追加しました")
        
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="追加", command=add_tasks).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def add_notification(self):
        """通知を追加"""
        hour = self.hour_var.get()
        minute = self.minute_var.get()
        message = self.notification_entry.get().strip()
        
        if not message:
            messagebox.showwarning("警告", "メッセージを入力してください")
            return
        
        # 繰り返し設定を取得
        repeat_days = []
        for day_key, var in self.repeat_vars.items():
            if var.get():
                repeat_days.append(day_key)
        
        if not repeat_days:
            messagebox.showwarning("警告", "繰り返す曜日を選択してください")
            return
        
        # 通知データを追加
        if "notifications" not in self.tasks:
            self.tasks["notifications"] = []
        
        notification = {
            "time": f"{hour}:{minute}",
            "message": message,
            "repeat": repeat_days,
            "enabled": True
        }
        
        self.tasks["notifications"].append(notification)
        self.save_tasks()
        self.refresh_notification_list()
        self.notification_entry.delete(0, tk.END)
        
        # チェックボックスをリセット
        for var in self.repeat_vars.values():
            var.set(False)
    
    def delete_notification(self):
        """通知を削除"""
        selection = self.notification_listbox.curselection()
        if selection and "notifications" in self.tasks:
            index = selection[0]
            del self.tasks["notifications"][index]
            self.save_tasks()
            self.refresh_notification_list()
    
    def refresh_notification_list(self):
        """通知リストを更新"""
        self.notification_listbox.delete(0, tk.END)
        if "notifications" in self.tasks:
            for notif in self.tasks["notifications"]:
                repeat_text = self.format_repeat_days(notif["repeat"])
                display = f"{notif['time']} - {notif['message']} ({repeat_text})"
                self.notification_listbox.insert(tk.END, display)
    
    def format_repeat_days(self, days):
        """繰り返し曜日を整形"""
        day_map = {
            "mon": "月", "tue": "火", "wed": "水", "thu": "木",
            "fri": "金", "sat": "土", "sun": "日", "daily": "毎日"
        }
        if "daily" in days:
            return "毎日"
        return "".join([day_map.get(d, d) for d in days])
    
    def test_notification(self):
        """テスト通知"""
        self.show_notification("テスト通知", "これは通知のテストです")
    
    def show_notification(self, title, message):
        """通知を表示"""
        # Windowsの通知音を鳴らす
        try:
            winsound.MessageBeep(winsound.MB_ICONASTERISK)
        except:
            pass
        
        # メッセージボックスで通知
        notification_window = tk.Toplevel(self.root)
        notification_window.title(title)
        notification_window.geometry("350x150")
        notification_window.attributes('-topmost', True)
        
        # 中央に配置
        notification_window.update_idletasks()
        x = (notification_window.winfo_screenwidth() // 2) - (notification_window.winfo_width() // 2)
        y = (notification_window.winfo_screenheight() // 2) - (notification_window.winfo_height() // 2)
        notification_window.geometry(f"+{x}+{y}")
        
        # メッセージ
        ttk.Label(notification_window, text="⏰", font=("", 24)).pack(pady=10)
        ttk.Label(notification_window, text=message, font=("", 12), wraplength=300).pack(pady=10)
        ttk.Button(notification_window, text="OK", command=notification_window.destroy).pack(pady=10)
        
        # 自動的に閉じる（30秒後）
        notification_window.after(30000, notification_window.destroy)
    
    def start_notification_thread(self):
        """通知チェックスレッドを開始"""
        self.stop_notification = False
        self.notification_thread = threading.Thread(target=self.check_notifications, daemon=True)
        self.notification_thread.start()
    
    def check_notifications(self):
        """定期的に通知をチェック"""
        checked_notifications = set()
        
        while not self.stop_notification:
            try:
                now = datetime.now()
                current_time = now.strftime("%H:%M")
                current_day = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日"][now.weekday()]
                current_day_en = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"][now.weekday()]
                
                # 1分ごとにチェック（秒は無視）
                check_key = f"{now.strftime('%Y-%m-%d-%H-%M')}"
                
                if check_key not in checked_notifications:
                    # 時間通知タブの通知
                    if "notifications" in self.tasks:
                        for notif in self.tasks["notifications"]:
                            if notif.get("enabled", True) and notif["time"] == current_time:
                                # 曜日チェック
                                if "daily" in notif["repeat"] or current_day_en in notif["repeat"]:
                                    self.root.after(0, self.show_notification, "リマインダー", notif["message"])
                    
                    # 曜日別タスクの通知
                    if "weekly_tasks" in self.tasks and current_day in self.tasks["weekly_tasks"]:
                        for task in self.tasks["weekly_tasks"][current_day]:
                            if isinstance(task, dict):
                                if task.get("notify", False) and task.get("time", "") == current_time:
                                    task_text = task.get("text", "")
                                    self.root.after(0, self.show_notification, 
                                                  f"{current_day}の業務", task_text)
                    
                    checked_notifications.add(check_key)
                    
                    # 古いチェックキーを削除（メモリ節約）
                    if len(checked_notifications) > 1440:  # 1日分
                        checked_notifications.clear()
                
                time.sleep(30)  # 30秒ごとにチェック
            except Exception as e:
                print(f"通知チェックエラー: {e}")
                time.sleep(60)
    
    def edit_today_memo(self):
        """今日のタスクのメモを編集"""
        selection = self.today_listbox.curselection()
        if not selection:
            messagebox.showwarning("警告", "メモを編集するタスクを選択してください")
            return
        
        if "today_tasks" not in self.tasks:
            return
        
        index = selection[0]
        task = self.tasks["today_tasks"][index]
        
        # メモ編集ダイアログ
        dialog = tk.Toplevel(self.root)
        dialog.title("タスクメモ")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # タスク名表示
        ttk.Label(dialog, text=f"タスク: {task['text']}", 
                 font=("", 10, "bold"), wraplength=450).pack(pady=10, padx=10)
        
        # メモ入力エリア
        ttk.Label(dialog, text="メモ:").pack(anchor=tk.W, padx=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15, wrap=tk.WORD)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        # 既存のメモを表示
        if "memo" in task:
            text_area.insert("1.0", task["memo"])
        
        def save_memo():
            memo_content = text_area.get("1.0", tk.END).strip()
            self.tasks["today_tasks"][index]["memo"] = memo_content
            self.save_tasks()
            dialog.destroy()
            messagebox.showinfo("完了", "メモを保存しました")
        
        # ボタン
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="保存", command=save_memo).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def edit_weekly_memo(self):
        """曜日別業務のメモを編集"""
        selection = self.weekly_listbox.curselection()
        if not selection:
            messagebox.showwarning("警告", "メモを編集する業務を選択してください")
            return
        
        weekday = self.weekday_var.get()
        if "weekly_tasks" not in self.tasks or weekday not in self.tasks["weekly_tasks"]:
            return
        
        index = selection[0]
        
        # weekly_tasksを辞書形式に変換（まだ文字列リストの場合）
        if isinstance(self.tasks["weekly_tasks"][weekday][index], str):
            task_text = self.tasks["weekly_tasks"][weekday][index]
            self.tasks["weekly_tasks"][weekday][index] = {"text": task_text, "memo": ""}
        
        task = self.tasks["weekly_tasks"][weekday][index]
        
        # メモ編集ダイアログ
        dialog = tk.Toplevel(self.root)
        dialog.title("業務メモ")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # 業務名表示
        task_text = task if isinstance(task, str) else task.get("text", "")
        ttk.Label(dialog, text=f"業務: {task_text}", 
                 font=("", 10, "bold"), wraplength=450).pack(pady=10, padx=10)
        
        # メモ入力エリア
        ttk.Label(dialog, text="メモ:").pack(anchor=tk.W, padx=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15, wrap=tk.WORD)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        # 既存のメモを表示
        if isinstance(task, dict) and "memo" in task:
            text_area.insert("1.0", task["memo"])
        
        def save_memo():
            memo_content = text_area.get("1.0", tk.END).strip()
            if isinstance(self.tasks["weekly_tasks"][weekday][index], str):
                self.tasks["weekly_tasks"][weekday][index] = {
                    "text": self.tasks["weekly_tasks"][weekday][index],
                    "memo": memo_content
                }
            else:
                self.tasks["weekly_tasks"][weekday][index]["memo"] = memo_content
            self.save_tasks()
            dialog.destroy()
            messagebox.showinfo("完了", "メモを保存しました")
        
        # ボタン
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="保存", command=save_memo).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def edit_calendar_memo(self):
        """カレンダータスクのメモを編集"""
        selection = self.calendar_listbox.curselection()
        if not selection:
            messagebox.showwarning("警告", "メモを編集するタスクを選択してください")
            return
        
        date_key = self.selected_date.strftime("%Y-%m-%d")
        if "calendar_tasks" not in self.tasks or date_key not in self.tasks["calendar_tasks"]:
            return
        
        index = selection[0]
        
        # 出退勤情報の行をスキップ
        if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
            if index <= 1:  # 出退勤情報と空行
                messagebox.showinfo("情報", "出退勤記録にはメモを追加できません")
                return
            index -= 2  # 出退勤情報の分を調整
        
        if index >= len(self.tasks["calendar_tasks"][date_key]):
            return
        
        task = self.tasks["calendar_tasks"][date_key][index]
        
        # メモ編集ダイアログ
        dialog = tk.Toplevel(self.root)
        dialog.title("タスクメモ")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # タスク名表示
        ttk.Label(dialog, text=f"タスク: {task['text']}", 
                 font=("", 10, "bold"), wraplength=450).pack(pady=10, padx=10)
        
        # メモ入力エリア
        ttk.Label(dialog, text="メモ:").pack(anchor=tk.W, padx=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15, wrap=tk.WORD)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        # 既存のメモを表示
        if "memo" in task:
            text_area.insert("1.0", task["memo"])
        
        def save_memo():
            memo_content = text_area.get("1.0", tk.END).strip()
            self.tasks["calendar_tasks"][date_key][index]["memo"] = memo_content
            self.save_tasks()
            dialog.destroy()
            messagebox.showinfo("完了", "メモを保存しました")
        
        # ボタン
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="保存", command=save_memo).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def export_today_tasks(self):
        """今日のタスクを出力"""
        today = datetime.now()
        filename = f"今日のタスク_{today.strftime('%Y%m%d')}.txt"
        filepath = os.path.join(os.path.expanduser("~"), "Desktop", filename)
        
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write("=" * 50 + "\n")
                f.write(f"今日のタスク - {today.year}年{today.month}月{today.day}日\n")
                f.write("=" * 50 + "\n\n")
                
                if "today_tasks" in self.tasks and self.tasks["today_tasks"]:
                    for i, task in enumerate(self.tasks["today_tasks"], 1):
                        status = "✓ 完了" if task.get("completed", False) else "○ 未完了"
                        f.write(f"{i}. [{status}] {task['text']}\n")
                        
                        if "memo" in task and task["memo"]:
                            f.write(f"   メモ: {task['memo']}\n")
                        f.write("\n")
                else:
                    f.write("タスクはありません\n")
            
            messagebox.showinfo("完了", f"ファイルを保存しました:\n{filepath}")
        except Exception as e:
            messagebox.showerror("エラー", f"ファイルの保存に失敗しました:\n{str(e)}")
    
    def export_weekly_tasks(self):
        """曜日別業務を出力"""
        filename = f"曜日別業務_{datetime.now().strftime('%Y%m%d')}.txt"
        filepath = os.path.join(os.path.expanduser("~"), "Desktop", filename)
        
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write("=" * 50 + "\n")
                f.write("曜日別業務一覧\n")
                f.write("=" * 50 + "\n\n")
                
                weekdays = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日"]
                
                if "weekly_tasks" in self.tasks:
                    for weekday in weekdays:
                        f.write(f"【{weekday}】\n")
                        f.write("-" * 40 + "\n")
                        
                        if weekday in self.tasks["weekly_tasks"] and self.tasks["weekly_tasks"][weekday]:
                            for i, task in enumerate(self.tasks["weekly_tasks"][weekday], 1):
                                if isinstance(task, dict):
                                    f.write(f"{i}. {task.get('text', task)}\n")
                                    if "memo" in task and task["memo"]:
                                        f.write(f"   メモ: {task['memo']}\n")
                                else:
                                    f.write(f"{i}. {task}\n")
                                f.write("\n")
                        else:
                            f.write("業務なし\n\n")
                        f.write("\n")
                else:
                    f.write("登録された業務はありません\n")
            
            messagebox.showinfo("完了", f"ファイルを保存しました:\n{filepath}")
        except Exception as e:
            messagebox.showerror("エラー", f"ファイルの保存に失敗しました:\n{str(e)}")
    
    def export_calendar_tasks(self):
        """カレンダータスクを出力"""
        date_key = self.selected_date.strftime("%Y-%m-%d")
        date_obj = self.selected_date
        filename = f"タスク_{date_obj.strftime('%Y%m%d')}.txt"
        filepath = os.path.join(os.path.expanduser("~"), "Desktop", filename)
        
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write("=" * 50 + "\n")
                f.write(f"{date_obj.year}年{date_obj.month}月{date_obj.day}日のタスク\n")
                f.write("=" * 50 + "\n\n")
                
                # 出退勤情報
                if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
                    record = self.tasks["attendance"][date_key]
                    f.write("【出退勤記録】\n")
                    f.write(f"出勤: {record.get('checkin', '--:--')}\n")
                    f.write(f"退勤: {record.get('checkout', '--:--')}\n")
                    
                    if "checkin" in record and "checkout" in record:
                        work_time = self.calculate_work_hours(record["checkin"], record["checkout"])
                        f.write(f"勤務時間: {work_time}\n")
                    f.write("\n")
                
                # タスク
                f.write("【タスク】\n")
                if "calendar_tasks" in self.tasks and date_key in self.tasks["calendar_tasks"]:
                    for i, task in enumerate(self.tasks["calendar_tasks"][date_key], 1):
                        status = "✓ 完了" if task.get("completed", False) else "○ 未完了"
                        f.write(f"{i}. [{status}] {task['text']}\n")
                        
                        if "memo" in task and task["memo"]:
                            f.write(f"   メモ: {task['memo']}\n")
                        f.write("\n")
                else:
                    f.write("タスクはありません\n")
            
            messagebox.showinfo("完了", f"ファイルを保存しました:\n{filepath}")
        except Exception as e:
            messagebox.showerror("エラー", f"ファイルの保存に失敗しました:\n{str(e)}")
    
    def export_attendance(self):
        """出退勤記録を出力"""
        filename = f"出退勤記録_{datetime.now().strftime('%Y%m')}.txt"
        filepath = os.path.join(os.path.expanduser("~"), "Desktop", filename)
        
        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write("=" * 60 + "\n")
                f.write("出退勤記録\n")
                f.write("=" * 60 + "\n\n")
                
                if "attendance" in self.tasks and self.tasks["attendance"]:
                    # 日付でソート
                    sorted_dates = sorted(self.tasks["attendance"].keys())
                    
                    total_minutes = 0
                    count = 0
                    
                    for date_key in sorted_dates:
                        record = self.tasks["attendance"][date_key]
                        date_obj = datetime.strptime(date_key, "%Y-%m-%d")
                        date_display = f"{date_obj.year}/{date_obj.month:02d}/{date_obj.day:02d}({['月', '火', '水', '木', '金', '土', '日'][date_obj.weekday()]})"
                        
                        checkin = record.get("checkin", "--:--")
                        checkout = record.get("checkout", "--:--")
                        
                        work_time = "--:--"
                        if "checkin" in record and "checkout" in record:
                            work_time = self.calculate_work_hours(record["checkin"], record["checkout"])
                            
                            # 合計時間計算
                            try:
                                checkin_dt = datetime.strptime(record["checkin"], "%H:%M")
                                checkout_dt = datetime.strptime(record["checkout"], "%H:%M")
                                if checkout_dt < checkin_dt:
                                    checkout_dt += timedelta(days=1)
                                diff = checkout_dt - checkin_dt
                                total_minutes += int(diff.total_seconds() / 60)
                                count += 1
                            except:
                                pass
                        
                        f.write(f"{date_display}  出勤:{checkin}  退勤:{checkout}  勤務:{work_time}\n")
                    
                    # 統計情報
                    if count > 0:
                        avg_minutes = total_minutes // count
                        total_hours = total_minutes // 60
                        total_mins = total_minutes % 60
                        avg_hours = avg_minutes // 60
                        avg_mins = avg_minutes % 60
                        
                        f.write("\n" + "=" * 60 + "\n")
                        f.write(f"統計（記録日数: {count}日）\n")
                        f.write(f"合計勤務時間: {total_hours}時間{total_mins:02d}分\n")
                        f.write(f"平均勤務時間: {avg_hours}時間{avg_mins:02d}分\n")
                else:
                    f.write("記録はありません\n")
            
            messagebox.showinfo("完了", f"ファイルを保存しました:\n{filepath}")
        except Exception as e:
            messagebox.showerror("エラー", f"ファイルの保存に失敗しました:\n{str(e)}")
    
    def sync_from_outlook(self):
        """Outlookから予定とタスクを同期"""
        if not OUTLOOK_AVAILABLE:
            messagebox.showerror("エラー", "Outlook連携機能を使用するには\npywin32ライブラリが必要です。\n\nコマンドプロンプトで以下を実行してください:\npip install pywin32")
            return
        
        try:
            # Outlook接続
            outlook = win32com.client.Dispatch("Outlook.Application")
            namespace = outlook.GetNamespace("MAPI")
            
            # 同期設定ダイアログ
            dialog = tk.Toplevel(self.root)
            dialog.title("Outlook同期設定")
            dialog.geometry("500x450")
            dialog.transient(self.root)
            dialog.grab_set()
            
            ttk.Label(dialog, text="Outlook同期設定", 
                     font=("", 11, "bold")).pack(pady=10)
            
            # アカウント情報表示
            account_frame = ttk.LabelFrame(dialog, text="アカウント情報", padding="10")
            account_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
            
            # アカウント一覧取得
            accounts = namespace.Accounts
            account_list = []
            for i in range(1, accounts.Count + 1):
                account = accounts.Item(i)
                account_list.append(account.DisplayName)
            
            if account_list:
                account_info = "検出されたアカウント:\n" + "\n".join([f"  • {acc}" for acc in account_list])
            else:
                account_info = "アカウントが検出されませんでした"
            
            ttk.Label(account_frame, text=account_info, justify=tk.LEFT).pack(anchor=tk.W)
            
            # カレンダーフォルダ選択
            folder_frame = ttk.LabelFrame(dialog, text="カレンダー選択", padding="10")
            folder_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
            
            # 利用可能なカレンダーフォルダを取得
            calendar_folders = []
            try:
                # デフォルトカレンダー
                default_calendar = namespace.GetDefaultFolder(9)
                calendar_folders.append(("既定のカレンダー", default_calendar))
                
                # 全フォルダを検索してカレンダーを探す
                for i in range(1, accounts.Count + 1):
                    try:
                        account = accounts.Item(i)
                        delivery_store = account.DeliveryStore
                        root_folder = delivery_store.GetRootFolder()
                        
                        # カレンダーフォルダを探す
                        for folder in root_folder.Folders:
                            if folder.DefaultItemType == 1:  # 1 = olAppointmentItem
                                folder_name = f"{account.DisplayName} - {folder.Name}"
                                calendar_folders.append((folder_name, folder))
                    except:
                        continue
            except Exception as e:
                print(f"フォルダ取得エラー: {e}")
            
            folder_var = tk.StringVar()
            if calendar_folders:
                folder_names = [name for name, folder in calendar_folders]
                folder_var.set(folder_names[0])
                
                ttk.Label(folder_frame, text="読み込むカレンダー:").pack(anchor=tk.W, pady=(0, 5))
                folder_combo = ttk.Combobox(folder_frame, textvariable=folder_var, 
                                           values=folder_names, state="readonly", width=40)
                folder_combo.pack(fill=tk.X)
            else:
                ttk.Label(folder_frame, text="カレンダーが見つかりません", 
                         foreground="red").pack(anchor=tk.W)
            
            # 同期オプション
            options_frame = ttk.LabelFrame(dialog, text="同期項目", padding="10")
            options_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
            
            sync_calendar_var = tk.BooleanVar(value=True)
            sync_tasks_var = tk.BooleanVar(value=True)
            
            ttk.Checkbutton(options_frame, text="📅 カレンダーの予定", 
                           variable=sync_calendar_var).pack(anchor=tk.W, pady=2)
            ttk.Checkbutton(options_frame, text="✅ Outlookタスク", 
                           variable=sync_tasks_var).pack(anchor=tk.W, pady=2)
            
            # 期間設定
            period_frame = ttk.Frame(options_frame)
            period_frame.pack(fill=tk.X, pady=5)
            
            ttk.Label(period_frame, text="同期期間:").pack(side=tk.LEFT, padx=(0, 5))
            period_var = tk.IntVar(value=30)
            ttk.Spinbox(period_frame, from_=1, to=90, textvariable=period_var, 
                       width=5).pack(side=tk.LEFT)
            ttk.Label(period_frame, text="日間").pack(side=tk.LEFT, padx=(5, 0))
            
            # デバッグモード
            debug_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(options_frame, text="🔍 詳細情報を表示（デバッグモード）", 
                           variable=debug_var).pack(anchor=tk.W, pady=2)
            
            def execute_sync():
                try:
                    days = period_var.get()
                    start_date = datetime.now()
                    end_date = start_date + timedelta(days=days)
                    
                    # 選択されたカレンダーを取得
                    selected_folder = None
                    if calendar_folders:
                        selected_name = folder_var.get()
                        for name, folder in calendar_folders:
                            if name == selected_name:
                                selected_folder = folder
                                break
                    
                    added_count = 0
                    debug_info = []
                    
                    # カレンダー予定を同期
                    if sync_calendar_var.get():
                        count, debug = self.import_outlook_calendar(
                            namespace, start_date, end_date, 
                            selected_folder, debug_var.get()
                        )
                        added_count += count
                        debug_info.extend(debug)
                    
                    # タスクを同期
                    if sync_tasks_var.get():
                        count, debug = self.import_outlook_tasks(namespace, debug_var.get())
                        added_count += count
                        debug_info.extend(debug)
                    
                    dialog.destroy()
                    self.refresh_display()
                    
                    # 結果表示
                    result_msg = f"{added_count}件の予定・タスクを追加しました"
                    
                    if debug_var.get() and debug_info:
                        result_msg += "\n\n【デバッグ情報】\n" + "\n".join(debug_info[:20])
                        if len(debug_info) > 20:
                            result_msg += f"\n... 他 {len(debug_info) - 20}件"
                    
                    messagebox.showinfo("完了", result_msg)
                    
                except Exception as e:
                    import traceback
                    error_detail = traceback.format_exc()
                    messagebox.showerror("エラー", f"同期中にエラーが発生しました:\n{str(e)}\n\n詳細:\n{error_detail[:200]}")
            
            # ボタン
            button_frame = ttk.Frame(dialog)
            button_frame.pack(pady=10)
            
            ttk.Button(button_frame, text="同期開始", command=execute_sync).pack(side=tk.LEFT, padx=5)
            ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
            
        except Exception as e:
            import traceback
            error_detail = traceback.format_exc()
            messagebox.showerror("エラー", f"Outlookへの接続に失敗しました:\n{str(e)}\n\nOutlookが起動していることを確認してください。\n\n詳細:\n{error_detail[:300]}")
    
    def import_outlook_calendar(self, namespace, start_date, end_date, calendar_folder=None, debug_mode=False):
        """Outlookのカレンダーから予定をインポート"""
        debug_info = []
        
        try:
            # カレンダーフォルダを取得
            if calendar_folder is None:
                calendar = namespace.GetDefaultFolder(9)  # 9 = olFolderCalendar
                debug_info.append("既定のカレンダーを使用")
            else:
                calendar = calendar_folder
                debug_info.append(f"カレンダー: {calendar.Name}")
            
            appointments = calendar.Items
            
            # 日付でソート
            appointments.Sort("[Start]")
            
            # 予定の総数
            total_appointments = appointments.Count
            debug_info.append(f"カレンダー内の総予定数: {total_appointments}")
            
            # 期間でフィルタ
            filter_str = f"[Start] >= '{start_date.strftime('%m/%d/%Y')}' AND [Start] <= '{end_date.strftime('%m/%d/%Y')}'"
            debug_info.append(f"フィルタ条件: {filter_str}")
            
            try:
                filtered = appointments.Restrict(filter_str)
                filtered_count = filtered.Count
                debug_info.append(f"期間内の予定数: {filtered_count}")
            except Exception as e:
                debug_info.append(f"フィルタエラー: {e}")
                # フィルタなしで全件取得を試みる
                filtered = appointments
                filtered_count = filtered.Count
                debug_info.append(f"全予定を取得: {filtered_count}")
            
            added_count = 0
            
            if "calendar_tasks" not in self.tasks:
                self.tasks["calendar_tasks"] = {}
            
            for i, appointment in enumerate(filtered):
                try:
                    # 予定の開始時刻
                    start = appointment.Start
                    
                    # 日付チェック
                    if hasattr(start, 'year'):
                        # 期間内かチェック
                        if start.date() < start_date.date() or start.date() > end_date.date():
                            continue
                        
                        date_key = start.strftime("%Y-%m-%d")
                        time_str = start.strftime("%H:%M")
                        
                        # 件名
                        subject = appointment.Subject if appointment.Subject else "(件名なし)"
                        
                        # 場所情報
                        location = ""
                        if hasattr(appointment, 'Location') and appointment.Location:
                            location = f" @{appointment.Location}"
                        
                        # タスクテキスト
                        task_text = f"[{time_str}] {subject}{location}"
                        
                        if debug_mode and i < 5:  # 最初の5件をデバッグ表示
                            debug_info.append(f"予定 {i+1}: {date_key} - {task_text}")
                        
                        # 重複チェック
                        if date_key not in self.tasks["calendar_tasks"]:
                            self.tasks["calendar_tasks"][date_key] = []
                        
                        existing_texts = [task["text"] for task in self.tasks["calendar_tasks"][date_key]]
                        
                        if task_text not in existing_texts:
                            # メモに詳細情報を追加
                            memo = ""
                            if hasattr(appointment, 'Body') and appointment.Body:
                                memo = appointment.Body[:500]  # 最初の500文字
                            
                            self.tasks["calendar_tasks"][date_key].append({
                                "text": task_text,
                                "completed": False,
                                "memo": memo,
                                "from_outlook": True
                            })
                            added_count += 1
                        else:
                            if debug_mode:
                                debug_info.append(f"スキップ（重複）: {task_text}")
                
                except Exception as e:
                    debug_info.append(f"予定 {i+1} の処理エラー: {e}")
                    continue
            
            debug_info.append(f"追加された予定: {added_count}件")
            self.save_tasks()
            return added_count, debug_info
            
        except Exception as e:
            debug_info.append(f"カレンダー同期エラー: {e}")
            import traceback
            debug_info.append(traceback.format_exc()[:200])
            return 0, debug_info
    
    def import_outlook_tasks(self, namespace, debug_mode=False):
        """Outlookのタスクをインポート"""
        debug_info = []
        
        try:
            # タスクフォルダを取得（13 = olFolderTasks）
            tasks_folder = namespace.GetDefaultFolder(13)
            outlook_tasks = tasks_folder.Items
            
            total_tasks = outlook_tasks.Count
            debug_info.append(f"Outlookタスク総数: {total_tasks}")
            
            added_count = 0
            
            if "today_tasks" not in self.tasks:
                self.tasks["today_tasks"] = []
            
            # 既存のタスクテキスト
            existing_texts = [task["text"] for task in self.tasks["today_tasks"]]
            
            for i, outlook_task in enumerate(outlook_tasks):
                try:
                    # 完了していないタスクのみ
                    if not outlook_task.Complete:
                        subject = outlook_task.Subject
                        
                        # 重要度を表示
                        importance = ""
                        if hasattr(outlook_task, 'Importance'):
                            if outlook_task.Importance == 2:  # High
                                importance = "❗ "
                        
                        task_text = importance + subject
                        
                        if debug_mode and i < 5:
                            debug_info.append(f"タスク {i+1}: {task_text}")
                        
                        # 重複チェック
                        if task_text not in existing_texts and subject not in existing_texts:
                            # メモに詳細情報
                            memo = ""
                            if hasattr(outlook_task, 'Body') and outlook_task.Body:
                                memo = outlook_task.Body[:500]
                            
                            # 期限情報を追加
                            if hasattr(outlook_task, 'DueDate'):
                                try:
                                    due_date = outlook_task.DueDate
                                    if hasattr(due_date, 'strftime'):
                                        memo = f"期限: {due_date.strftime('%Y/%m/%d')}\n\n" + memo
                                except:
                                    pass
                            
                            self.tasks["today_tasks"].append({
                                "text": task_text,
                                "completed": False,
                                "memo": memo,
                                "from_outlook": True
                            })
                            added_count += 1
                
                except Exception as e:
                    debug_info.append(f"タスク {i+1} の処理エラー: {e}")
                    continue
            
            debug_info.append(f"追加されたタスク: {added_count}件")
            self.save_tasks()
            return added_count, debug_info
            
        except Exception as e:
            debug_info.append(f"タスク同期エラー: {e}")
            import traceback
            debug_info.append(traceback.format_exc()[:200])
            return 0, debug_info
    
    def add_today_task(self):
        task_text = self.today_entry.get().strip()
        if task_text:
            if "today_tasks" not in self.tasks:
                self.tasks["today_tasks"] = []
            self.tasks["today_tasks"].append({"text": task_text, "completed": False})
            self.today_entry.delete(0, tk.END)
            self.refresh_today_list()
            self.save_tasks()
    
    def toggle_today_task(self):
        selection = self.today_listbox.curselection()
        if selection and "today_tasks" in self.tasks:
            index = selection[0]
            self.tasks["today_tasks"][index]["completed"] = not self.tasks["today_tasks"][index]["completed"]
            self.refresh_today_list()
            self.save_tasks()
    
    def delete_today_task(self):
        selection = self.today_listbox.curselection()
        if selection and "today_tasks" in self.tasks:
            index = selection[0]
            del self.tasks["today_tasks"][index]
            self.refresh_today_list()
            self.save_tasks()
    
    def add_weekly_task_with_time(self):
        """時刻付きで曜日別業務を追加"""
        task_text = self.weekly_entry.get().strip()
        if not task_text:
            return
        
        weekday = self.weekday_var.get()
        hour = self.weekly_hour.get()
        minute = self.weekly_minute.get()
        time_str = f"{hour}:{minute}"
        
        if "weekly_tasks" not in self.tasks:
            self.tasks["weekly_tasks"] = {}
        if weekday not in self.tasks["weekly_tasks"]:
            self.tasks["weekly_tasks"][weekday] = []
        
        # 時刻付きタスクとして保存
        self.tasks["weekly_tasks"][weekday].append({
            "text": task_text,
            "time": time_str,
            "memo": "",
            "notify": True  # 通知有効
        })
        
        # 時刻順にソート
        self.tasks["weekly_tasks"][weekday].sort(key=lambda x: x.get("time", "99:99") if isinstance(x, dict) else "99:99")
        
        self.weekly_entry.delete(0, tk.END)
        self.refresh_weekly_display()
        self.save_tasks()
    
    def edit_weekly_task_time(self, weekday):
        """曜日別業務の時刻を編集"""
        listbox = self.weekly_listboxes[weekday]
        selection = listbox.curselection()
        
        if not selection:
            return
        
        if "weekly_tasks" not in self.tasks or weekday not in self.tasks["weekly_tasks"]:
            return
        
        index = selection[0]
        tasks = self.tasks["weekly_tasks"][weekday]
        
        if index >= len(tasks):
            return
        
        task = tasks[index]
        
        # 編集ダイアログ
        dialog = tk.Toplevel(self.root)
        dialog.title("業務編集")
        dialog.geometry("400x300")
        dialog.transient(self.root)
        dialog.grab_set()
        
        # タスク情報
        if isinstance(task, dict):
            task_text = task.get("text", str(task))
            task_time = task.get("time", "")
            task_notify = task.get("notify", True)
        else:
            task_text = str(task)
            task_time = ""
            task_notify = False
        
        # 業務名
        ttk.Label(dialog, text="業務名:").pack(anchor=tk.W, padx=10, pady=(10, 0))
        text_entry = ttk.Entry(dialog, width=40)
        text_entry.insert(0, task_text)
        text_entry.pack(padx=10, pady=(0, 10), fill=tk.X)
        
        # 時刻設定
        time_frame = ttk.Frame(dialog)
        time_frame.pack(fill=tk.X, padx=10, pady=(0, 10))
        
        ttk.Label(time_frame, text="時刻:").pack(side=tk.LEFT, padx=(0, 5))
        
        hour_var = tk.StringVar(value=task_time.split(":")[0] if task_time else "09")
        minute_var = tk.StringVar(value=task_time.split(":")[1] if task_time and ":" in task_time else "00")
        
        ttk.Spinbox(time_frame, from_=0, to=23, textvariable=hour_var, 
                   width=4, format="%02.0f").pack(side=tk.LEFT)
        ttk.Label(time_frame, text=":").pack(side=tk.LEFT, padx=2)
        ttk.Spinbox(time_frame, from_=0, to=59, textvariable=minute_var, 
                   width=4, format="%02.0f").pack(side=tk.LEFT)
        
        # 通知設定
        notify_var = tk.BooleanVar(value=task_notify)
        ttk.Checkbutton(dialog, text="この時刻に通知する", 
                       variable=notify_var).pack(anchor=tk.W, padx=10, pady=5)
        
        def save_changes():
            new_text = text_entry.get().strip()
            if new_text:
                new_time = f"{hour_var.get()}:{minute_var.get()}"
                
                if isinstance(task, dict):
                    self.tasks["weekly_tasks"][weekday][index] = {
                        "text": new_text,
                        "time": new_time,
                        "memo": task.get("memo", ""),
                        "notify": notify_var.get()
                    }
                else:
                    self.tasks["weekly_tasks"][weekday][index] = {
                        "text": new_text,
                        "time": new_time,
                        "memo": "",
                        "notify": notify_var.get()
                    }
                
                # 時刻順にソート
                self.tasks["weekly_tasks"][weekday].sort(key=lambda x: x.get("time", "99:99") if isinstance(x, dict) else "99:99")
                
                self.save_tasks()
                self.refresh_weekly_display()
                dialog.destroy()
        
        # ボタン
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=20)
        
        ttk.Button(button_frame, text="保存", command=save_changes).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def edit_weekly_memo_new(self):
        """週表示での曜日別業務メモ編集"""
        weekday = self.weekday_var.get()
        listbox = self.weekly_listboxes[weekday]
        selection = listbox.curselection()
        
        if not selection:
            messagebox.showwarning("警告", "メモを編集する業務を選択してください")
            return
        
        if "weekly_tasks" not in self.tasks or weekday not in self.tasks["weekly_tasks"]:
            return
        
        index = selection[0]
        task = self.tasks["weekly_tasks"][weekday][index]
        
        # 辞書形式に変換
        if isinstance(task, str):
            self.tasks["weekly_tasks"][weekday][index] = {
                "text": task,
                "time": "",
                "memo": "",
                "notify": False
            }
            task = self.tasks["weekly_tasks"][weekday][index]
        
        # メモ編集ダイアログ
        dialog = tk.Toplevel(self.root)
        dialog.title("業務メモ")
        dialog.geometry("500x400")
        dialog.transient(self.root)
        dialog.grab_set()
        
        task_text = task.get("text", str(task))
        ttk.Label(dialog, text=f"業務: {task_text}", 
                 font=("", 10, "bold"), wraplength=450).pack(pady=10, padx=10)
        
        ttk.Label(dialog, text="メモ:").pack(anchor=tk.W, padx=10)
        
        text_frame = ttk.Frame(dialog)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 10))
        
        text_area = scrolledtext.ScrolledText(text_frame, width=50, height=15, wrap=tk.WORD)
        text_area.pack(fill=tk.BOTH, expand=True)
        
        if isinstance(task, dict) and "memo" in task:
            text_area.insert("1.0", task["memo"])
        
        def save_memo():
            memo_content = text_area.get("1.0", tk.END).strip()
            self.tasks["weekly_tasks"][weekday][index]["memo"] = memo_content
            self.save_tasks()
            self.refresh_weekly_display()
            dialog.destroy()
            messagebox.showinfo("完了", "メモを保存しました")
        
        button_frame = ttk.Frame(dialog)
        button_frame.pack(pady=10)
        
        ttk.Button(button_frame, text="保存", command=save_memo).pack(side=tk.LEFT, padx=5)
        ttk.Button(button_frame, text="キャンセル", command=dialog.destroy).pack(side=tk.LEFT, padx=5)
    
    def delete_weekly_task_new(self):
        """週表示での曜日別業務削除"""
        weekday = self.weekday_var.get()
        listbox = self.weekly_listboxes[weekday]
        selection = listbox.curselection()
        
        if not selection:
            messagebox.showwarning("警告", "削除する業務を選択してください")
            return
        
        if "weekly_tasks" not in self.tasks or weekday not in self.tasks["weekly_tasks"]:
            return
        
        index = selection[0]
        
        if messagebox.askyesno("確認", "この業務を削除しますか？"):
            del self.tasks["weekly_tasks"][weekday][index]
            self.save_tasks()
            self.refresh_weekly_display()
    
    def refresh_weekly_display(self):
        """週表示の全リストボックスを更新"""
        weekdays = ["月曜日", "火曜日", "水曜日", "木曜日", "金曜日", "土曜日", "日曜日"]
        
        for weekday in weekdays:
            listbox = self.weekly_listboxes[weekday]
            listbox.delete(0, tk.END)
            
            if "weekly_tasks" in self.tasks and weekday in self.tasks["weekly_tasks"]:
                for task in self.tasks["weekly_tasks"][weekday]:
                    if isinstance(task, dict):
                        time_str = task.get("time", "")
                        text = task.get("text", str(task))
                        has_memo = "memo" in task and task["memo"]
                        notify_icon = "🔔" if task.get("notify", False) else ""
                        
                        if time_str:
                            display = f"{time_str} {text}"
                        else:
                            display = f"      {text}"
                        
                        if has_memo:
                            display += " 📝"
                        if notify_icon:
                            display += f" {notify_icon}"
                    else:
                        display = f"      {task}"
                    
                    listbox.insert(tk.END, display)
    
    def add_weekly_task(self):
        task_text = self.weekly_entry.get().strip()
        if task_text:
            weekday = self.weekday_var.get()
            if "weekly_tasks" not in self.tasks:
                self.tasks["weekly_tasks"] = {}
            if weekday not in self.tasks["weekly_tasks"]:
                self.tasks["weekly_tasks"][weekday] = []
            self.tasks["weekly_tasks"][weekday].append(task_text)
            self.weekly_entry.delete(0, tk.END)
            self.refresh_weekly_list()
            self.save_tasks()
    
    def delete_weekly_task(self):
        selection = self.weekly_listbox.curselection()
        if selection and "weekly_tasks" in self.tasks:
            weekday = self.weekday_var.get()
            if weekday in self.tasks["weekly_tasks"]:
                index = selection[0]
                del self.tasks["weekly_tasks"][weekday][index]
                self.refresh_weekly_list()
                self.save_tasks()
    
    def add_calendar_task(self):
        task_text = self.calendar_entry.get().strip()
        if task_text:
            date_key = self.selected_date.strftime("%Y-%m-%d")
            if "calendar_tasks" not in self.tasks:
                self.tasks["calendar_tasks"] = {}
            if date_key not in self.tasks["calendar_tasks"]:
                self.tasks["calendar_tasks"][date_key] = []
            self.tasks["calendar_tasks"][date_key].append({"text": task_text, "completed": False})
            self.calendar_entry.delete(0, tk.END)
            self.refresh_calendar_tasks()
            self.draw_calendar()
            self.save_tasks()
    
    def toggle_calendar_task(self):
        selection = self.calendar_listbox.curselection()
        if selection and "calendar_tasks" in self.tasks:
            date_key = self.selected_date.strftime("%Y-%m-%d")
            if date_key in self.tasks["calendar_tasks"]:
                index = selection[0]
                self.tasks["calendar_tasks"][date_key][index]["completed"] = not self.tasks["calendar_tasks"][date_key][index]["completed"]
                self.refresh_calendar_tasks()
                self.save_tasks()
    
    def delete_calendar_task(self):
        selection = self.calendar_listbox.curselection()
        if selection and "calendar_tasks" in self.tasks:
            date_key = self.selected_date.strftime("%Y-%m-%d")
            if date_key in self.tasks["calendar_tasks"]:
                index = selection[0]
                del self.tasks["calendar_tasks"][date_key][index]
                self.refresh_calendar_tasks()
                self.draw_calendar()
                self.save_tasks()
    
    def select_date(self, row, col):
        btn = self.calendar_buttons[row][col]
        if btn['text'] and btn['text'].split('\n')[0] != '':
            day = int(btn['text'].split('\n')[0])
            self.selected_date = datetime(self.current_date.year, self.current_date.month, day)
            self.refresh_calendar_tasks()
            self.draw_calendar()
    
    def prev_month(self):
        self.current_date = self.current_date.replace(day=1) - timedelta(days=1)
        self.draw_calendar()
    
    def next_month(self):
        last_day = monthrange(self.current_date.year, self.current_date.month)[1]
        self.current_date = self.current_date.replace(day=last_day) + timedelta(days=1)
        self.draw_calendar()
    
    def go_to_today(self):
        self.current_date = datetime.now()
        self.selected_date = self.current_date
        self.draw_calendar()
        self.refresh_calendar_tasks()
    
    def draw_calendar(self):
        year = self.current_date.year
        month = self.current_date.month
        
        self.month_label.config(text=f"{year}年 {month}月")
        
        first_day = datetime(year, month, 1)
        first_weekday = first_day.weekday()
        num_days = monthrange(year, month)[1]
        
        for i in range(6):
            for j in range(7):
                self.calendar_buttons[i][j].config(text="", state=tk.DISABLED, bg="SystemButtonFace")
        
        day = 1
        for i in range(6):
            for j in range(7):
                week_index = i * 7 + j
                if week_index >= first_weekday and day <= num_days:
                    date = datetime(year, month, day)
                    date_key = date.strftime("%Y-%m-%d")
                    
                    # タスク数
                    task_count = 0
                    if "calendar_tasks" in self.tasks and date_key in self.tasks["calendar_tasks"]:
                        task_count = len(self.tasks["calendar_tasks"][date_key])
                    
                    # 出退勤記録の有無
                    has_attendance = False
                    attendance_info = ""
                    if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
                        has_attendance = True
                        record = self.tasks["attendance"][date_key]
                        if "checkin" in record and "checkout" in record:
                            attendance_info = "⏰"
                        elif "checkin" in record:
                            attendance_info = "🔵"
                    
                    btn = self.calendar_buttons[i][j]
                    display_text = str(day)
                    if task_count > 0:
                        display_text += f"\n●{task_count}"
                    if has_attendance:
                        display_text += f" {attendance_info}"
                    
                    btn.config(text=display_text, state=tk.NORMAL)
                    
                    if date.date() == datetime.now().date():
                        btn.config(bg="lightblue")
                    elif date.date() == self.selected_date.date():
                        btn.config(bg="lightgreen")
                    else:
                        btn.config(bg="SystemButtonFace")
                    
                    day += 1
    
    def refresh_today_list(self):
        self.today_listbox.delete(0, tk.END)
        
        today = datetime.now()
        self.today_label.config(text=f"{today.year}年{today.month}月{today.day}日 ({['月', '火', '水', '木', '金', '土', '日'][today.weekday()]})")
        
        if "today_tasks" in self.tasks:
            for task in self.tasks["today_tasks"]:
                prefix = "✓ " if task["completed"] else "○ "
                display = prefix + task["text"]
                if "memo" in task and task["memo"]:
                    display += " 📝"
                self.today_listbox.insert(tk.END, display)
                if task["completed"]:
                    self.today_listbox.itemconfig(tk.END, fg="gray")
    
    def auto_checkin_on_startup(self):
        """起動時に自動出勤記録"""
        date_key = datetime.now().strftime("%Y-%m-%d")
        
        # 今日の出勤記録があるかチェック
        has_checkin = False
        if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
            if "checkin" in self.tasks["attendance"][date_key]:
                has_checkin = True
        
        # 出勤記録がない場合のみ確認
        if not has_checkin:
            # ウィンドウが表示された後に確認ダイアログを表示
            self.root.after(500, self.show_checkin_dialog)
    
    def show_checkin_dialog(self):
        """出勤記録確認ダイアログ"""
        now = datetime.now()
        time_str = now.strftime("%H:%M")
        
        response = messagebox.askyesno(
            "出勤記録", 
            f"出勤時刻を記録しますか？\n\n現在時刻: {time_str}",
            default=messagebox.YES
        )
        
        if response:
            self.record_checkin()
    
    def auto_checkout_on_close(self):
        """終了時に自動退勤記録"""
        date_key = datetime.now().strftime("%Y-%m-%d")
        
        # 出勤記録があり、退勤記録がない場合
        has_checkin = False
        has_checkout = False
        
        if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
            has_checkin = "checkin" in self.tasks["attendance"][date_key]
            has_checkout = "checkout" in self.tasks["attendance"][date_key]
        
        if has_checkin and not has_checkout:
            now = datetime.now()
            time_str = now.strftime("%H:%M")
            
            response = messagebox.askyesno(
                "退勤記録", 
                f"退勤時刻を記録しますか？\n\n現在時刻: {time_str}",
                default=messagebox.YES
            )
            
            if response:
                self.record_checkout()
    
    def refresh_weekly_list(self):
        self.weekly_listbox.delete(0, tk.END)
        weekday = self.weekday_var.get()
        
        if "weekly_tasks" in self.tasks and weekday in self.tasks["weekly_tasks"]:
            for task in self.tasks["weekly_tasks"][weekday]:
                if isinstance(task, dict):
                    text = task.get("text", str(task))
                    has_memo = "memo" in task and task["memo"]
                    display = "• " + text
                    if has_memo:
                        display += " 📝"
                else:
                    display = "• " + task
                self.weekly_listbox.insert(tk.END, display)
    
    def refresh_calendar_tasks(self):
        self.calendar_listbox.delete(0, tk.END)
        date_key = self.selected_date.strftime("%Y-%m-%d")
        
        # 出退勤情報を表示
        if "attendance" in self.tasks and date_key in self.tasks["attendance"]:
            record = self.tasks["attendance"][date_key]
            checkin = record.get("checkin", "--:--")
            checkout = record.get("checkout", "--:--")
            work_time = "--:--"
            if "checkin" in record and "checkout" in record:
                work_time = self.calculate_work_hours(record["checkin"], record["checkout"])
            
            attendance_text = f"🕐 出勤:{checkin} 退勤:{checkout} ({work_time})"
            self.calendar_listbox.insert(tk.END, attendance_text)
            self.calendar_listbox.itemconfig(tk.END, fg="blue")
            self.calendar_listbox.insert(tk.END, "")  # 空行
        
        # タスクを表示
        if "calendar_tasks" in self.tasks and date_key in self.tasks["calendar_tasks"]:
            for task in self.tasks["calendar_tasks"][date_key]:
                prefix = "✓ " if task["completed"] else "○ "
                display = prefix + task["text"]
                if "memo" in task and task["memo"]:
                    display += " 📝"
                self.calendar_listbox.insert(tk.END, display)
                if task["completed"]:
                    self.calendar_listbox.itemconfig(tk.END, fg="gray")
    
    def refresh_display(self):
        self.refresh_today_list()
        self.refresh_weekly_display()
        self.refresh_notification_list()
        self.refresh_attendance_display()
        self.draw_calendar()
        self.refresh_calendar_tasks()
    
    def toggle_topmost(self):
        self.root.attributes('-topmost', self.topmost_var.get())
    
    def save_tasks(self):
        try:
            # ローカルに保存
            with open(self.data_file, 'w', encoding='utf-8') as f:
                json.dump(self.tasks, f, ensure_ascii=False, indent=2)
            
            # Firebaseにも保存
            if self.firebase_sync_enabled:
                self.save_to_firebase()
        except Exception as e:
            print(f"保存エラー: {e}")
    
    def load_tasks(self):
        if os.path.exists(self.data_file):
            try:
                with open(self.data_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                print(f"読み込みエラー: {e}")
                return {}
        return {}
    
    def on_closing(self):
        # 終了時に自動退勤記録
        self.auto_checkout_on_close()
        
        # 通知スレッド停止
        self.stop_notification = True
        if self.notification_thread:
            self.notification_thread.join(timeout=1)
        
        # データ保存
        self.save_tasks()
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = TaskManagerApp(root)
    root.mainloop()
