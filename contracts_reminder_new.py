import pandas as pd
import os
from datetime import datetime
import tkinter as tk
from tkinter import messagebox
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
# 引入弹窗库用于显示“关于”信息
from tkinter import simpledialog

# ================= 1. 基础配置与数据读取 =================
FILE_PATH = r'C:\合同明细表.xlsx'
COL_NAME = '合同名称'
COL_DATE = '到期日期'

# 检查文件是否存在
if not os.path.exists(FILE_PATH):
    error_msg = f"错误：找不到指定的Excel文件。\n请将 '合同明细表.xlsx' 放置在以下路径：\n{FILE_PATH}"
    print(error_msg)
    messagebox.showerror("文件未找到", error_msg)
    exit()

try:
    df = pd.read_excel(FILE_PATH)
    df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors='coerce')
except Exception as e:
    error_msg = f"读取Excel文件失败，请检查文件格式或列名是否正确！\n错误信息：{e}"
    print(error_msg)
    messagebox.showerror("读取失败", error_msg)
    exit()

# 获取当前系统日期
today = datetime.today()

# 准备4个空列表
urgent_15 = []          # 15天之内
urgent_30 = []          # 16-30天之内
urgent_60 = []          # 31-60天之内
warning_90 = []         # 61-90天之内

# ================= 2. 遍历表格，按逻辑分类合同 =================
for index, row in df.iterrows():
    expiry_date = row[COL_DATE]
    contract_name = row[COL_NAME]
    
    if pd.isna(expiry_date):
        continue
        
    days_left = (expiry_date - today).days
    
    if 0 < days_left <= 15:
        urgent_15.append(f"【{contract_name}】到期日期：{expiry_date.strftime('%Y-%m-%d')} (剩余 {days_left} 天)")
    elif 15 < days_left <= 30:
        urgent_30.append(f"【{contract_name}】到期日期：{expiry_date.strftime('%Y-%m-%d')} (剩余 {days_left} 天)")
    elif 30 < days_left <= 60:
        urgent_60.append(f"【{contract_name}】到期日期：{expiry_date.strftime('%Y-%m-%d')} (剩余 {days_left} 天)")
    elif 60 < days_left <= 90:
        warning_90.append(f"【{contract_name}】到期日期：{expiry_date.strftime('%Y-%m-%d')} (剩余 {days_left} 天)")

# ================= 3. 汇总所有即将到期的合同信息 =================
final_title = "合同到期智能提醒"
final_message_parts = []

if urgent_15:
    final_message_parts.append(("--- 距离到期不足15天的合同 ---", urgent_15, "red", 25)) 
if urgent_30:
    final_message_parts.append(("\n--- 距离到期16-30天的合同 ---", urgent_30, "orange", 20))
if urgent_60:
    final_message_parts.append(("\n--- 距离到期31-60天的合同 ---", urgent_60, "gold", 15))
if warning_90:
    final_message_parts.append(("\n--- 距离到期61-90天的合同 ---", warning_90, "dodgerblue", 10))
if not final_message_parts:
    final_message_parts.append(("提示", ["您当前的合同均没有在90天内到期的！一切正常。"], "green", 10))

# ================= 4. 打印到终端 =================
print("="*50)
print("合同到期提醒报告")
print("="*50)
for part in final_message_parts:
    print(part[0])
    print("\n".join(part[1]))
print("="*50)

# ================= 5. 使用 ttkbootstrap 创建美观的详细信息弹窗 =================
def show_detailed_notification(title, message_data):
    # 使用 ttkbootstrap 的 Window 替代原生 tk.Tk，并应用 'cosmo' 清新主题
    root = ttk.Window(themename="cosmo") 
    root.title(title)
    root.geometry("1200x800") 
    # 【新增】固定窗口大小，不允许用户随意调整
    root.resizable(True, True) 

    # --- 图标设置 ---
    icon_loaded_successfully = False # 用于跟踪是否成功设置图标

    # 1. 尝试加载 PNG 图标并防止垃圾回收
    try:
        icon_img = tk.PhotoImage(file="icon.png")
        print(f"✅ PNG 图标文件加载成功！尺寸: {icon_img.width()}x{icon_img.height()}")
        
        # 尝试设置为 PhotoImage
        root.iconphoto(False, icon_img) # 注意：这里用 False，只设置窗口图标
        # 关键：防止对象被回收
        root._icon_img = icon_img 
        icon_loaded_successfully = True
        print("✅ 成功使用 PNG 图标设置主窗口图标。")
    except Exception as e:
        print(f"⚠️ 加载或设置 PNG 图标失败: {e}")

    # 2. 如果 PNG 失败，尝试加载 ICO 图标
    if not icon_loaded_successfully:
        try:
            root.iconbitmap("icon.ico")
            print("✅ 成功使用 ICO 图标设置主窗口图标。")
            icon_loaded_successfully = True
        except Exception as e:
            print(f"❌ 加载或设置 ICO 图标失败: {e}")

    # 3. 如果两种方式都失败，给出提示
    if not icon_loaded_successfully:
        print("💡 提示：无法设置自定义图标，将使用默认图标。")

    # --- 使用 grid 配置窗口整体布局 ---
    root.grid_rowconfigure(0, weight=1) # 内容区占据大部分空间
    root.grid_rowconfigure(1, weight=0) # 按钮区不扩展
    root.grid_columnconfigure(0, weight=1) # 整列扩展

    # --- 创建内容主框架，用于放置文本框和滚动条 (Grid Row 0) ---
    main_frame = ttk.Frame(root)
    main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=(10, 5)) # pady=(top, bottom) 分别设置上下边距
    main_frame.grid_rowconfigure(0, weight=1) # 使内部的 text_area 扩展
    main_frame.grid_columnconfigure(0, weight=1) # 使内部的 text_area 扩展

    # --- 创建 Text 控件和 Scrollbars ---
    # 【关键修改】将 wrap 从 WORD 改为 NONE，启用水平滚动
    text_area = tk.Text(main_frame, wrap=tk.NONE, font=("微软雅黑", 10), state='normal')

    # 创建垂直滚动条
    v_scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=text_area.yview)
    # 创建水平滚动条
    h_scrollbar = ttk.Scrollbar(main_frame, orient=tk.HORIZONTAL, command=text_area.xview)

    # 将滚动条与 Text 控件关联
    text_area.config(yscrollcommand=v_scrollbar.set, xscrollcommand=h_scrollbar.set)

    # 使用 grid 布局管理 Text 和滚动条
    # 文本区域位于左上
    text_area.grid(row=0, column=0, sticky="nsew")
    # 垂直滚动条位于右侧
    v_scrollbar.grid(row=0, column=1, sticky="ns")
    # 水平滚动条位于下方
    h_scrollbar.grid(row=1, column=0, sticky="ew")


    # --- 请确保这部分 '关于' 按钮的代码存在 ---
    # 在窗口右上角增加一个"关于"按钮
    def show_about():
        # 点击按钮后弹出的注意事项描述
        about_text = "【发展计划部琢磨】\n\n1. 本工具在每天电脑开机时会自动读取本地合同统计表的Excel文件数据并弹窗提醒。\n2. Excel文件需保存在C盘根目录下，文件名为\"合同明细表\"。\n3.Excel文件设置4列字段，分别是合同名称、合同编号、签订日期、到期日期；其中签订日期和到期日期的内容格式为\"2026/12/1\" 。"

        # 创建一个临时的顶层窗口作为 messagebox 的父窗口
        temp_toplevel = tk.Toplevel()
        temp_toplevel.withdraw() # 立即隐藏这个临时窗口，我们只需要它的上下文
        temp_toplevel.transient(root) # 将其设置为 root 的模态对话框（可选，但推荐）
        temp_toplevel.focus_set() # 将焦点设置回这个临时窗口（可选）

        # 尝试为这个临时窗口设置图标，它将传递给 messagebox
        try:
            # 如果主窗口成功设置了图标，那么它被保存在 root._icon 中
            if hasattr(root, '_icon'):
                # 使用与主窗口相同的 PhotoImage 对象
                temp_toplevel.iconphoto(True, root._icon)
            else:
                # 如果主窗口图标加载失败，尝试重新加载一次
                # 首先尝试 PNG
                try:
                    temp_icon_img = tk.PhotoImage(file="icon.png")
                    temp_toplevel.iconphoto(True, temp_icon_img)
                    # 注意：这里不能像主窗口那样存为属性，因为 temp_toplevel 会很快被销毁
                    # 所以我们只能临时设置，弹窗显示期间图标有效
                    print("ℹ️ 为 '关于' 弹窗临时加载并设置了 PNG 图标。")
                except Exception as e:
                    print(f"⚠️ 为 '关于' 弹窗加载 PNG 图标失败: {e}")
                    # 尝试 ICO
                    try:
                        temp_toplevel.iconbitmap("icon.ico")
                        print("ℹ️ 为 '关于' 弹窗临时加载并设置了 ICO 图标。")
                    except Exception as e2:
                        print(f"⚠️ 为 '关于' 弹窗加载 ICO 图标也失败: {e2}")
        except Exception as icon_error:
            print(f"⚠️ 尝试为 '关于' 弹窗设置图标时发生错误: {icon_error}")

        # 显示 messagebox，并指定临时窗口为父窗口
        messagebox.showinfo("关于本工具", about_text, parent=temp_toplevel)

        # 销毁临时窗口
        temp_toplevel.destroy()

    # 使用 ttkbootstrap 的美化按钮
    # 【关键】请务必确保这一行代码存在并且位置正确
    about_btn = ttk.Button(root, text="关于", command=show_about, bootstyle="info-outline")
    about_btn.place(relx=1.0, rely=0.0, anchor='ne', x=-10, y=10) # 定位在右上角
    # --- '关于' 按钮代码结束 ---


    # 为不同类别的合同设置不同的颜色和超大字号
    # 定义颜色映射（ttkbootstrap/tkinter 标准颜色名）
    color_map = {
        "red": "#dc3545",      # 红色 (紧急)
        "orange": "#fd7e14",   # 橙色 
        "gold": "#ffc107",     # 金色 
        "dodgerblue": "#0dcaf0", # 蓝色
        "green": "#198754"     # 绿色 (无到期提醒时)
    }

    # --- 预先一次性配置好所有可能用到的标签 ---
    # 假设你知道所有可能的 (color_key, size_multiplier) 组合
    possible_combinations = [
        ("red", 25),       # 15天内
        ("orange", 20),    # 16-30天
        ("gold", 15),      # 31-60天 - 这里使用 gold
        ("dodgerblue", 10), # 61-90天
        ("green", 10)      # 无到期
    ]

    for color_key, size_multiplier in possible_combinations:
        # 为标题和内容创建唯一的标签名
        title_tag_name = f"title_{color_key}_{size_multiplier}"
        content_tag_name = f"content_{color_key}_{size_multiplier}"

        # 配置标题标签 (加粗)
        text_area.tag_config(
            title_tag_name,
            foreground=color_map.get(color_key, "black"), # 这里会查找 red, orange, gold, dodgerblue, green
            font=("微软雅黑", size_multiplier, "bold")
        )
        # 配置内容标签 (普通)
        text_area.tag_config(
            content_tag_name,
            foreground=color_map.get(color_key, "black"),
            font=("微软雅黑", size_multiplier)
        )

    # --- 循环插入文本，并应用预配置的标签 ---
    for title_text, contract_list, color_key, size_multiplier in message_data:
        # 为标题和内容获取对应的标签名
        title_tag_name = f"title_{color_key}_{size_multiplier}"
        content_tag_name = f"content_{color_key}_{size_multiplier}"

        # 插入大字号的标题，并应用对应的标签
        text_area.insert(tk.END, title_text + "\n", (title_tag_name,))
        
        # 插入对应字号的合同详情，并应用对应的标签
        for contract in contract_list:
            text_area.insert(tk.END, contract + "\n", (content_tag_name,))
        
        text_area.insert(tk.END, "\n") # 类别之间增加空行

    text_area.configure(state='disabled') # 设置为只读

    # --- 创建按钮框架，用于放置关闭按钮 (Grid Row 1) ---
    button_frame = ttk.Frame(root)
    button_frame.grid(row=1, column=0, sticky="", pady=10) # sticky="" 使按钮框架不拉伸，pady 设置上下边距

    # 【修改】将关闭按钮放入 button_frame
    close_button = ttk.Button(button_frame, text="我知道了，关闭提醒", command=root.destroy, bootstyle="danger", width=20)
    close_button.pack() # pack 使按钮居中放置在 frame 内

    # 让窗口居中显示
    root.update_idletasks()
    x = (root.winfo_screenwidth() // 2) - (root.winfo_reqwidth() // 2)
    y = (root.winfo_screenheight() // 2) - (root.winfo_reqheight() // 2)
    root.geometry(f"+{x}+{y}")
    root.mainloop()

# 调用函数显示详细弹窗
show_detailed_notification(final_title, final_message_parts)