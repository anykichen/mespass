import pandas as pd
import pyautogui
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import time
import threading
import sys
import os
import subprocess
from typing import List, Dict, Optional

# -------------------------- 窗口管理（Windows为主）--------------------------
import pygetwindow as gw

# -------------------------- 全局配置与数据加载 --------------------------
# Excel文件路径（请确保文件和程序在同一文件夹，或填写完整路径）
EXCEL_FILE_PATH = "MFG Production Log.xlsx"

# 过帐配置
INPUT_INTERVAL = 0.8  # 每个序号输入间隔（秒），可根据MES响应速度调整
AFTER_ENTER_WAIT = 1.2  # 回车后等待时间（秒），给MES处理时间
ERROR_CHECK_INTERVAL = 0.5  # 报错检测间隔（秒）

# 全局数据变量
serial_to_pallet: Dict[str, str] = {}  # 序号 -> 栈板号
pallet_to_serials: Dict[str, List[str]] = {}  # 栈板号 -> 所有序号列表
is_running = False  # 过帐是否正在运行
is_paused = False  # 过帐是否暂停
current_pallet: Optional[str] = None
current_serial_list: List[str] = []
current_index = 0
state_lock = threading.Lock()  # 线程安全锁
target_window_title: Optional[str] = None  # 目标窗口标题
input_position: Optional[tuple] = None  # MES过帐栏的屏幕坐标 (x, y)

# -------------------------- 数据加载函数 --------------------------
def select_excel_file():
    """打开文件选择对话框，选择Excel文件并自动加载"""
    filepath = filedialog.askopenfilename(
        title="选择Excel生产日志文件",
        filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
    )
    if filepath:
        global EXCEL_FILE_PATH
        EXCEL_FILE_PATH = filepath
        # 只显示文件名，完整路径存到全局变量
        file_path_var.set(f"已选择：{os.path.basename(filepath)}")
        # 自动加载选中的文件
        load_excel_data()
    else:
        file_path_var.set("未选择文件")

def load_excel_data() -> bool:
    """加载Excel数据，构建映射关系"""
    global serial_to_pallet, pallet_to_serials
    if not EXCEL_FILE_PATH or not os.path.exists(EXCEL_FILE_PATH):
        messagebox.showerror("文件错误", "请先选择一个有效的Excel文件！")
        return False
    try:
        # 读取Excel文件
        df = pd.read_excel(EXCEL_FILE_PATH)
        # 校验列名
        if '序号' not in df.columns or '包装栈板' not in df.columns:
            messagebox.showerror("数据错误", "Excel文件必须包含'序号'和'包装栈板'两列！")
            return False
        
        # 去重空值
        df = df.dropna(subset=['序号', '包装栈板'])
        df['序号'] = df['序号'].astype(str).str.strip()
        df['包装栈板'] = df['包装栈板'].astype(str).str.strip()
        
        # 构建序号到栈板的映射
        serial_to_pallet = dict(zip(df['序号'], df['包装栈板']))
        
        # 构建栈板到所有序号的映射
        pallet_to_serials = df.groupby('包装栈板')['序号'].apply(list).to_dict()
        
        messagebox.showinfo("加载成功", f"Excel数据加载完成！\n文件：{os.path.basename(EXCEL_FILE_PATH)}\n共加载 {len(serial_to_pallet)} 个序号\n共 {len(pallet_to_serials)} 个栈板")
        # 加载成功后更新按钮状态
        update_control_buttons()
        return True
    except Exception as e:
        messagebox.showerror("加载失败", f"Excel文件加载失败：{str(e)}")
        return False

# -------------------------- 窗口管理函数（Windows）--------------------------
def get_all_windows() -> List[str]:
    """获取所有可见窗口的标题列表"""
    windows = []
    try:
        for win in gw.getAllWindows():
            title = win.title.strip()
            if title != '' and win.isVisible and not win.isMinimized:
                windows.append(title)
    except Exception:
        pass
    if not windows:
        windows = ["[未检测到窗口]"]
    return windows

def select_target_window(window_title: str) -> bool:
    """选择目标MES窗口"""
    global target_window_title
    if window_title.startswith("[未检测到"):
        target_window_title = None
        window_status_var.set("状态：请手动将MES窗口置于前台")
        return True
    target_window_title = window_title
    window_status_var.set(f"已选择：{window_title}")
    return True

def activate_target_window() -> bool:
    """激活目标窗口，聚焦到前台"""
    global target_window_title
    if not target_window_title:
        # 无窗口标题，假设用户已手动激活窗口
        time.sleep(0.3)
        return True
    
    try:
        wins = gw.getWindowsWithTitle(target_window_title)
        if wins:
            win = wins[0]
            # 如果窗口最小化了，先恢复
            if win.isMinimized:
                win.restore()
            if not win.isActive:
                win.activate()
            time.sleep(0.3)
            return True
        else:
            messagebox.showwarning("窗口提示", f"未找到窗口'{target_window_title}'，请重新选择或手动将MES窗口置于前台。")
            return False
    except Exception as e:
        messagebox.showerror("激活失败", f"窗口激活失败：{str(e)}\n请手动将MES窗口置于前台后重试。")
        return False

# -------------------------- 序号查询函数 --------------------------
def query_serial(serial_input: str) -> bool:
    """输入序号，查询对应栈板和所有序号列表"""
    global current_pallet, current_serial_list, current_index
    serial_input = serial_input.strip()
    if not serial_input:
        messagebox.showwarning("输入错误", "请输入要查询的序号！")
        return False
    
    # 检查是否已加载数据
    if not serial_to_pallet:
        messagebox.showerror("未加载数据", "请先选择并加载Excel文件！\n点击【选择Excel文件】→【加载数据】")
        return False
    
    # 查询栈板号
    if serial_input not in serial_to_pallet:
        # 显示提示：列出部分有效序号供参考
        sample_serials = list(serial_to_pallet.keys())[:5]
        sample_hint = "、".join(sample_serials)
        if len(serial_to_pallet) > 5:
            sample_hint += f"...等共{len(serial_to_pallet)}个"
        messagebox.showerror("查询失败", 
            f"未找到序号'{serial_input}'对应的栈板信息！\n\n"
            f"已加载数据：共 {len(serial_to_pallet)} 个序号\n"
            f"示例序号：{sample_hint}\n\n"
            f"请确认：\n1. 输入的序号是否正确\n2. Excel列名是否为'序号'和'包装栈板'")
        return False
    
    current_pallet = serial_to_pallet[serial_input]
    current_serial_list = pallet_to_serials[current_pallet]
    current_index = 0
    
    # 更新界面显示
    pallet_var.set(f"对应栈板号：{current_pallet}")
    serial_count_var.set(f"该栈板共 {len(current_serial_list)} 个序号")
    progress_var.set(f"进度：0/{len(current_serial_list)}")
    
    # 查询成功后启用启动按钮
    update_control_buttons()
    
    messagebox.showinfo("查询成功", f"查询成功！\n序号：{serial_input}\n对应栈板：{current_pallet}\n该栈板共 {len(current_serial_list)} 个序号")
    return True

# -------------------------- 报错检测函数 --------------------------
def check_mes_error() -> bool:
    """检测MES界面是否有报错弹窗，返回True表示有报错"""
    try:
        for win in gw.getAllWindows():
            if win.isVisible and win.title.strip() != '':
                title = win.title.lower()
                if any(keyword in title for keyword in ['报错', '错误', '失败', 'error', 'fail', 'warning']):
                    return True
    except Exception:
        pass
    return False

# -------------------------- 输入位置定位 --------------------------
def capture_input_position():
    """捕获MES过帐栏的屏幕坐标（3秒倒计时后将鼠标位置记录为目标输入位置）"""
    global input_position
    position_status_var.set("3秒后记录鼠标位置，请将鼠标移到MES过帐栏...")
    root.update()
    time.sleep(1)
    position_status_var.set("2秒...")
    root.update()
    time.sleep(1)
    position_status_var.set("1秒...")
    root.update()
    time.sleep(1)
    input_position = pyautogui.position()
    position_status_var.set(f"已定位！坐标：({input_position.x}, {input_position.y})")
    messagebox.showinfo("定位成功", f"输入位置已记录！\n坐标：({input_position.x}, {input_position.y})\n过帐时会自动先点击该位置。")

def clear_input_position():
    """清除已记录的输入位置"""
    global input_position
    input_position = None
    position_status_var.set("状态：未定位（请先定位MES过帐栏的输入位置）")

def click_input_position():
    """点击已记录的MES过帐栏位置"""
    global input_position
    if input_position is None:
        return False
    try:
        x, y = input_position.x, input_position.y
        pyautogui.click(x, y)
        time.sleep(0.3)
        return True
    except Exception as e:
        messagebox.showerror("点击失败", f"无法点击过帐栏位置：{str(e)}")
        return False

def type_and_enter(text: str):
    """输入文本并回车"""
    try:
        # 先全选已有内容，再输入新内容
        pyautogui.hotkey('ctrl', 'a')
        time.sleep(0.1)
        pyautogui.typewrite(text, interval=0.05)
        time.sleep(INPUT_INTERVAL)
        pyautogui.press('enter')
        return True
    except Exception as e:
        messagebox.showerror("输入失败", f"键盘输入失败：{str(e)}")
        return False

# -------------------------- 线程安全的界面更新 --------------------------
def safe_messagebox(level: str, title: str, message: str):
    """线程安全的消息框调用"""
    root.after(0, lambda: {
        'info': messagebox.showinfo,
        'warning': messagebox.showwarning,
        'error': messagebox.showerror
    }.get(level, messagebox.showinfo)(title, message))

def safe_update_progress(text: str):
    """线程安全的进度更新"""
    root.after(0, lambda: progress_var.set(text))

def safe_update_buttons():
    """线程安全的按钮状态更新"""
    root.after(0, update_control_buttons)

# -------------------------- 自动过帐核心函数 --------------------------
def run_posting_process():
    """自动过帐核心流程，运行在子线程中"""
    global is_running, is_paused, current_index
    if not current_serial_list:
        safe_messagebox('warning', "无数据", "请先查询序号，获取对应栈板的序号列表！")
        is_running = False
        safe_update_buttons()
        return
    
    if not activate_target_window():
        is_running = False
        safe_update_buttons()
        return
    
    total_count = len(current_serial_list)
    is_paused = False
    
    while current_index < total_count and is_running:
        # 检查是否暂停
        while is_paused and is_running:
            time.sleep(0.2)
        
        if not is_running:
            break
        
        # 检查报错
        if check_mes_error():
            is_paused = True
            safe_messagebox('error', "MES报错", 
                f"检测到MES界面报错！\n已暂停过帐，当前进度：{current_index}/{total_count}\n请处理报错后，点击【继续】按钮恢复过帐")
            safe_update_buttons()
            continue
        
        # 先点击MES过帐栏定位输入位置
        if input_position:
            if not click_input_position():
                safe_messagebox('error', "点击失败", "无法点击MES过帐栏位置，请重新定位。")
                is_running = False
                safe_update_buttons()
                return
        else:
            # 未定位输入位置，激活窗口后暂停提示用户
            safe_messagebox('warning', "未定位输入位置", 
                "请先在【定位输入位置】区域点击【开始定位】，将鼠标移到MES过帐栏记录坐标后再启动过帐。")
            is_running = False
            safe_update_buttons()
            return
        
        # 点击后延时确保焦点到位，然后输入序号并回车
        time.sleep(0.3)
        current_serial = current_serial_list[current_index]
        type_and_enter(current_serial)
        time.sleep(AFTER_ENTER_WAIT)
        
        # 线程安全地更新进度
        with state_lock:
            current_index += 1
            idx = current_index
        safe_update_progress(f"进度：{idx}/{total_count}")
    
    # 过帐完成
    if current_index >= total_count:
        safe_messagebox('info', "过帐完成", f"该栈板所有序号过帐完成！\n共完成 {total_count} 个序号的过帐")
        is_running = False
        safe_update_buttons()

# -------------------------- 界面控制函数 --------------------------
def start_posting():
    """启动过帐"""
    global is_running
    if is_running:
        return
    # 验证查询状态
    if not current_serial_list:
        messagebox.showwarning("无数据", "请先查询序号，获取对应栈板的序号列表！")
        return
    is_running = True
    update_control_buttons()
    # 启动子线程运行过帐流程
    posting_thread = threading.Thread(target=run_posting_process, daemon=True)
    posting_thread.start()

def pause_posting():
    """暂停过帐"""
    global is_paused
    if not is_running:
        return
    is_paused = True
    update_control_buttons()

def resume_posting():
    """继续过帐"""
    global is_paused
    if not is_running or not is_paused:
        return
    is_paused = False
    update_control_buttons()

def stop_posting():
    """停止过帐"""
    global is_running, is_paused
    is_running = False
    is_paused = False
    # 保留 current_index 以便查看停止位置
    progress_var.set(f"进度：{current_index}/{len(current_serial_list)} (已停止)")
    update_control_buttons()

def reset_posting():
    """重置过帐进度（从0开始）"""
    global current_index
    current_index = 0
    progress_var.set(f"进度：0/{len(current_serial_list)}")
    messagebox.showinfo("重置成功", "过帐进度已重置，下次将从第一个序号开始。")

def update_control_buttons():
    """更新控制按钮的可用状态"""
    if not is_running:
        start_btn.config(state=tk.NORMAL)
        pause_btn.config(state=tk.DISABLED)
        resume_btn.config(state=tk.DISABLED)
        stop_btn.config(state=tk.DISABLED)
        reset_btn.config(state=tk.NORMAL if current_serial_list else tk.DISABLED)
    else:
        if is_paused:
            start_btn.config(state=tk.DISABLED)
            pause_btn.config(state=tk.DISABLED)
            resume_btn.config(state=tk.NORMAL)
            stop_btn.config(state=tk.NORMAL)
            reset_btn.config(state=tk.DISABLED)
        else:
            start_btn.config(state=tk.DISABLED)
            pause_btn.config(state=tk.NORMAL)
            resume_btn.config(state=tk.DISABLED)
            stop_btn.config(state=tk.NORMAL)
            reset_btn.config(state=tk.DISABLED)

def refresh_window_list():
    """刷新窗口列表"""
    window_list = get_all_windows()
    window_combobox['values'] = window_list
    if window_list:
        window_combobox.current(0)

# -------------------------- 主界面构建 --------------------------
if __name__ == "__main__":
    # 主窗口
    root = tk.Tk()
    root.title("MES生产日志自动过帐程序")
    root.geometry("550x650")
    root.resizable(True, True)
    root.minsize(500, 600)

    # 1. Excel数据加载区域
    load_frame = ttk.LabelFrame(root, text="1. 数据加载", padding=10)
    load_frame.pack(fill=tk.X, padx=20, pady=5)

    file_select_frame = ttk.Frame(load_frame)
    file_select_frame.pack(fill=tk.X)

    file_path_var = tk.StringVar(value="未选择文件")
    file_label = ttk.Label(file_select_frame, textvariable=file_path_var, foreground="gray")
    file_label.pack(anchor=tk.W, pady=(0, 5))

    btn_frame = ttk.Frame(load_frame)
    btn_frame.pack(fill=tk.X)

    select_file_btn = ttk.Button(btn_frame, text="选择Excel文件", command=lambda: select_excel_file())
    select_file_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 2))

    load_btn = ttk.Button(btn_frame, text="加载数据", command=load_excel_data)
    load_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 0))

    # 2. MES窗口选择区域
    window_frame = ttk.LabelFrame(root, text="2. 选择MES过帐窗口", padding=10)
    window_frame.pack(fill=tk.X, padx=20, pady=5)

    window_select_frame = ttk.Frame(window_frame)
    window_select_frame.pack(fill=tk.X)

    window_combobox = ttk.Combobox(window_select_frame, state="readonly", width=45)
    window_combobox.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))

    refresh_win_btn = ttk.Button(window_select_frame, text="刷新窗口列表", command=lambda: refresh_window_list())
    refresh_win_btn.pack(side=tk.LEFT)

    select_win_btn = ttk.Button(window_select_frame, text="选择", command=lambda: select_target_window(window_combobox.get()))
    select_win_btn.pack(side=tk.LEFT, padx=(5, 0))

    window_status_var = tk.StringVar(value="状态：未选择（请点击刷新窗口列表）")
    window_status_label = ttk.Label(window_frame, textvariable=window_status_var, foreground="gray")
    window_status_label.pack(anchor=tk.W, pady=(5, 0))

    # 2.5. 输入位置定位区域
    position_frame = ttk.LabelFrame(root, text="2.5 定位MES过帐栏位置", padding=10)
    position_frame.pack(fill=tk.X, padx=20, pady=5)

    position_btn_frame = ttk.Frame(position_frame)
    position_btn_frame.pack(fill=tk.X)

    position_btn = ttk.Button(position_btn_frame, text="开始定位（3秒倒计时）", command=lambda: threading.Thread(target=capture_input_position, daemon=True).start())
    position_btn.pack(side=tk.LEFT, padx=(0, 5))

    clear_position_btn = ttk.Button(position_btn_frame, text="清除定位", command=clear_input_position)
    clear_position_btn.pack(side=tk.LEFT)

    position_status_var = tk.StringVar(value="状态：未定位（请先定位MES过帐栏的输入位置）")
    position_status_label = ttk.Label(position_frame, textvariable=position_status_var, foreground="gray")
    position_status_label.pack(anchor=tk.W, pady=(5, 0))

    # 3. 序号查询区域
    query_frame = ttk.LabelFrame(root, text="3. 序号查询", padding=10)
    query_frame.pack(fill=tk.X, padx=20, pady=5)

    serial_input_label = ttk.Label(query_frame, text="输入要查询的序号：")
    serial_input_label.pack(anchor=tk.W)

    serial_input_entry = ttk.Entry(query_frame, width=50)
    serial_input_entry.pack(fill=tk.X, pady=5)

    query_btn = ttk.Button(query_frame, text="查询对应栈板", command=lambda: query_serial(serial_input_entry.get()))
    query_btn.pack(fill=tk.X)

    # 4. 查询结果显示区域
    result_frame = ttk.LabelFrame(root, text="4. 查询结果", padding=10)
    result_frame.pack(fill=tk.X, padx=20, pady=5)

    pallet_var = tk.StringVar(value="对应栈板号：未查询")
    pallet_label = ttk.Label(result_frame, textvariable=pallet_var)
    pallet_label.pack(anchor=tk.W)

    serial_count_var = tk.StringVar(value="该栈板共 0 个序号")
    serial_count_label = ttk.Label(result_frame, textvariable=serial_count_var)
    serial_count_label.pack(anchor=tk.W)

    progress_var = tk.StringVar(value="进度：0/0")
    progress_label = ttk.Label(result_frame, textvariable=progress_var, font=("Arial", 10, "bold"))
    progress_label.pack(anchor=tk.W, pady=5)

    # 5. 过帐控制区域
    control_frame = ttk.LabelFrame(root, text="5. 过帐控制", padding=10)
    control_frame.pack(fill=tk.X, padx=20, pady=5)

    button_frame = ttk.Frame(control_frame)
    button_frame.pack(fill=tk.X)

    start_btn = ttk.Button(button_frame, text="启动过帐", command=start_posting, state=tk.DISABLED)
    start_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)

    pause_btn = ttk.Button(button_frame, text="暂停", command=pause_posting, state=tk.DISABLED)
    pause_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)

    resume_btn = ttk.Button(button_frame, text="继续", command=resume_posting, state=tk.DISABLED)
    resume_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)

    stop_btn = ttk.Button(button_frame, text="停止", command=stop_posting, state=tk.DISABLED)
    stop_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)

    reset_btn = ttk.Button(button_frame, text="重置进度", command=reset_posting, state=tk.DISABLED)
    reset_btn.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=2)

    # 启动时显示提示
    file_path_var.set("未选择文件（请点击下方按钮选择您的Excel文件）")

    # 主循环
    root.mainloop()
