import os
import time
import sys
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import datetime
import subprocess
import winshell
import ctypes
import win32com.client
import json
import threading
from PIL import Image, ImageTk


class AdvancedShutdownScheduler:
    def __init__(self, root):
        self.root = root
        root.title("高级定时任务管理")
        root.geometry("600x500")
        root.resizable(True, True)

        # 尝试设置任务栏图标
        try:
            icon_path = os.path.join(os.path.dirname(__file__), "icon.ico")
            root.iconbitmap(icon_path)
        except:
            pass

        # 创建标签框架
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(padx=10, pady=10, fill="both", expand=True)

        # 创建三个标签页
        self.one_time_tab = ttk.Frame(self.notebook)
        self.recurring_tab = ttk.Frame(self.notebook)
        self.task_manager_tab = ttk.Frame(self.notebook)

        self.notebook.add(self.one_time_tab, text="单次任务")
        self.notebook.add(self.recurring_tab, text="计划任务")
        self.notebook.add(self.task_manager_tab, text="任务管理")

        # 单次任务标签页
        self.setup_one_time_tab()

        # 计划任务标签页
        self.setup_recurring_tab()

        # 任务管理标签页
        self.setup_task_manager_tab()

        # 状态栏
        self.status_var = tk.StringVar(value="就绪")
        self.status_bar = ttk.Label(root, textvariable=self.status_var, relief="sunken", anchor="w")
        self.status_bar.pack(side="bottom", fill="x", padx=10, pady=5)

        # 加载任务列表
        self.load_tasks()

        # 检查管理员权限
        self.check_admin()

    def check_admin(self):
        """检查是否以管理员权限运行"""
        try:
            if ctypes.windll.shell32.IsUserAnAdmin() == 0:
                self.status_var.set("警告: 未以管理员权限运行，部分功能可能受限")
        except:
            pass

    def setup_one_time_tab(self):
        """设置单次任务标签页 - 重新调整布局"""
        main_frame = ttk.Frame(self.one_time_tab)
        main_frame.pack(padx=10, pady=10, fill="both", expand=True)

        # 操作设置框架
        settings_frame = ttk.LabelFrame(main_frame, text="任务设置")
        settings_frame.pack(padx=5, pady=5, fill="x")

        # 操作类型选择 - 使用网格布局
        ttk.Label(settings_frame, text="操作类型:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.action_var = tk.StringVar(value="关机")
        actions = ttk.Combobox(settings_frame, textvariable=self.action_var, state="readonly", width=10)
        actions['values'] = ("关机", "重启", "休眠")
        actions.grid(row=0, column=1, padx=5, pady=5, sticky="ew")

        # 模式选择
        ttk.Label(settings_frame, text="时间模式:").grid(row=0, column=2, padx=5, pady=5, sticky="w")
        self.mode_var = tk.StringVar(value="倒计时")
        modes = ttk.Combobox(settings_frame, textvariable=self.mode_var, state="readonly", width=10)
        modes['values'] = ("倒计时", "指定时间")
        modes.grid(row=0, column=3, padx=5, pady=5, sticky="ew")
        modes.bind("<<ComboboxSelected>>", self.update_fields)

        # 倒计时设置框架
        countdown_frame = ttk.LabelFrame(settings_frame, text="倒计时设置")
        countdown_frame.grid(row=1, column=0, columnspan=4, padx=5, pady=5, sticky="ew")

        ttk.Label(countdown_frame, text="倒计时(分钟):").pack(side="left", padx=5, pady=5)
        self.minutes_var = tk.StringVar(value="60")
        ttk.Entry(countdown_frame, textvariable=self.minutes_var, width=10).pack(side="left", padx=5, pady=5)

        # 指定时间设置框架
        datetime_frame = ttk.LabelFrame(settings_frame, text="指定时间设置")
        datetime_frame.grid(row=2, column=0, columnspan=4, padx=5, pady=5, sticky="ew")

        ttk.Label(datetime_frame, text="日期:").pack(side="left", padx=5, pady=5)
        self.date_var = tk.StringVar(value=time.strftime("%Y-%m-%d"))
        ttk.Entry(datetime_frame, textvariable=self.date_var, width=10).pack(side="left", padx=5, pady=5)

        ttk.Label(datetime_frame, text="时间(HH:MM):").pack(side="left", padx=5, pady=5)
        self.time_var = tk.StringVar(value="00:00")
        ttk.Entry(datetime_frame, textvariable=self.time_var, width=8).pack(side="left", padx=5, pady=5)

        # 初始显示倒计时设置
        datetime_frame.grid_remove()

        # 任务名称
        ttk.Label(settings_frame, text="任务名称:").grid(row=3, column=0, padx=5, pady=5, sticky="w")
        self.task_name_var = tk.StringVar(value="单次任务")
        ttk.Entry(settings_frame, textvariable=self.task_name_var, width=30).grid(
            row=3, column=1, columnspan=3, padx=5, pady=5, sticky="ew")

        # 按钮区域 - 使用框架包装
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=10)

        # 使用更大的按钮
        ttk.Button(btn_frame, text="设置任务", command=self.set_one_time_task, width=15).pack(
            side="left", padx=10, pady=5)
        ttk.Button(btn_frame, text="立即执行", command=self.execute_now, width=15).pack(
            side="left", padx=10, pady=5)
        ttk.Button(btn_frame, text="取消任务", command=self.cancel_task, width=15).pack(
            side="left", padx=10, pady=5)

        # 添加分隔线
        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=10)

        # 添加提示信息
        tips_frame = ttk.LabelFrame(main_frame, text="使用提示")
        tips_frame.pack(fill="x", padx=5, pady=5)

        tips = [
            "• 倒计时模式: 设置多少分钟后执行任务",
            "• 指定时间模式: 设置具体的日期和时间执行任务",
            "• 取消任务: 取消所有已设置的关机/重启计划",
            "• 立即执行: 马上执行选中的操作"
        ]

        for tip in tips:
            ttk.Label(tips_frame, text=tip).pack(anchor="w", padx=5, pady=2)

    def setup_recurring_tab(self):
        """设置计划任务标签页 - 重新调整布局"""
        main_frame = ttk.Frame(self.recurring_tab)
        main_frame.pack(padx=10, pady=10, fill="both", expand=True)

        # 操作设置框架
        settings_frame = ttk.LabelFrame(main_frame, text="任务设置")
        settings_frame.pack(padx=5, pady=5, fill="x")

        # 操作类型选择
        ttk.Label(settings_frame, text="操作类型:").grid(row=0, column=0, padx=5, pady=5, sticky="w")
        self.recur_action_var = tk.StringVar(value="关机")
        actions = ttk.Combobox(settings_frame, textvariable=self.recur_action_var, state="readonly", width=10)
        actions['values'] = ("关机", "重启", "休眠")
        actions.grid(row=0, column=1, padx=5, pady=5, sticky="ew")

        # 重复周期
        ttk.Label(settings_frame, text="重复周期:").grid(row=0, column=2, padx=5, pady=5, sticky="w")
        self.frequency_var = tk.StringVar(value="每天")
        frequencies = ttk.Combobox(settings_frame, textvariable=self.frequency_var, state="readonly", width=10)
        frequencies['values'] = ("每天", "每周", "每月", "启动时", "登录时")
        frequencies.grid(row=0, column=3, padx=5, pady=5, sticky="ew")

        # 时间设置
        ttk.Label(settings_frame, text="执行时间:").grid(row=1, column=0, padx=5, pady=5, sticky="w")
        self.recur_time_var = tk.StringVar(value="23:00")
        time_frame = ttk.Frame(settings_frame)
        time_frame.grid(row=1, column=1, columnspan=3, padx=5, pady=5, sticky="w")

        ttk.Label(time_frame, text="时间(HH:MM):").pack(side="left", padx=5, pady=5)
        ttk.Entry(time_frame, textvariable=self.recur_time_var, width=8).pack(side="left", padx=5, pady=5)
        ttk.Label(time_frame, text="(24小时制)").pack(side="left", padx=5, pady=5)

        # 任务名称
        ttk.Label(settings_frame, text="任务名称:").grid(row=2, column=0, padx=5, pady=5, sticky="w")
        self.recur_task_name_var = tk.StringVar(value="自动关机")
        ttk.Entry(settings_frame, textvariable=self.recur_task_name_var, width=30).grid(
            row=2, column=1, columnspan=3, padx=5, pady=5, sticky="ew")

        # 高级选项框架
        adv_frame = ttk.LabelFrame(settings_frame, text="高级选项")
        adv_frame.grid(row=3, column=0, columnspan=4, padx=5, pady=5, sticky="ew")

        # 使用网格布局高级选项
        ttk.Checkbutton(adv_frame, text="唤醒计算机运行此任务").grid(row=0, column=0, padx=10, pady=2, sticky="w")
        ttk.Checkbutton(adv_frame, text="如果任务失败，重新启动").grid(row=0, column=1, padx=10, pady=2, sticky="w")
        ttk.Checkbutton(adv_frame, text="如果运行时间过长则停止").grid(row=1, column=0, padx=10, pady=2, sticky="w")

        # 按钮区域 - 使用框架包装
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(pady=10)

        # 使用更大的按钮
        ttk.Button(btn_frame, text="创建计划任务", command=self.create_recurring_task, width=20).pack(
            side="left", padx=15, pady=5)
        ttk.Button(btn_frame, text="删除计划任务", command=self.delete_recurring_task, width=20).pack(
            side="left", padx=15, pady=5)

        # 添加分隔线
        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=10)

        # 添加提示信息
        tips_frame = ttk.LabelFrame(main_frame, text="使用提示")
        tips_frame.pack(fill="x", padx=5, pady=5)

        tips = [
            "• 创建计划任务: 设置重复执行的定时任务",
            "• 删除计划任务: 删除选中的计划任务(在任务管理中选择)",
            "• 高级选项: 根据需要设置任务执行的高级参数",
            "• 计划任务需要管理员权限才能创建和删除"
        ]

        for tip in tips:
            ttk.Label(tips_frame, text=tip).pack(anchor="w", padx=5, pady=2)

    def setup_task_manager_tab(self):
        """设置任务管理标签页"""
        # 任务列表框架
        list_frame = ttk.LabelFrame(self.task_manager_tab, text="任务列表")
        list_frame.pack(padx=10, pady=10, fill="both", expand=True)

        # 创建树形视图
        columns = ("name", "type", "action", "schedule", "next_run")
        self.task_tree = ttk.Treeview(list_frame, columns=columns, show="headings")

        # 设置列标题
        self.task_tree.heading("name", text="任务名称")
        self.task_tree.heading("type", text="类型")
        self.task_tree.heading("action", text="操作")
        self.task_tree.heading("schedule", text="计划")
        self.task_tree.heading("next_run", text="下次运行时间")

        # 设置列宽
        self.task_tree.column("name", width=150)
        self.task_tree.column("type", width=80)
        self.task_tree.column("action", width=80)
        self.task_tree.column("schedule", width=120)
        self.task_tree.column("next_run", width=150)

        # 添加滚动条
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical", command=self.task_tree.yview)
        self.task_tree.configure(yscrollcommand=scrollbar.set)

        # 布局
        self.task_tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # 按钮框架
        btn_frame = ttk.Frame(self.task_manager_tab)
        btn_frame.pack(padx=10, pady=5, fill="x")

        ttk.Button(btn_frame, text="刷新列表", command=self.load_tasks).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="导出任务", command=self.export_tasks).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="导入任务", command=self.import_tasks).pack(side="left", padx=5)
        ttk.Button(btn_frame, text="创建快捷方式", command=self.create_shortcut).pack(side="right", padx=5)

    def update_fields(self, event=None):
        """更新界面字段显示"""
        if self.mode_var.get() == "倒计时":
            # 隐藏指定时间框架，显示倒计时框架
            for widget in self.one_time_tab.winfo_children():
                if isinstance(widget, ttk.LabelFrame) and "指定时间设置" in widget.cget("text"):
                    widget.grid_remove()
                elif isinstance(widget, ttk.LabelFrame) and "倒计时设置" in widget.cget("text"):
                    widget.grid()
        else:
            # 隐藏倒计时框架，显示指定时间框架
            for widget in self.one_time_tab.winfo_children():
                if isinstance(widget, ttk.LabelFrame) and "倒计时设置" in widget.cget("text"):
                    widget.grid_remove()
                elif isinstance(widget, ttk.LabelFrame) and "指定时间设置" in widget.cget("text"):
                    widget.grid()

    def set_one_time_task(self):
        """设置单次任务"""
        try:
            action_map = {
                "关机": "/s",
                "重启": "/r",
                "休眠": "/h"
            }

            action = self.action_var.get()
            if action not in action_map:
                messagebox.showerror("错误", "不支持的操作类型")
                return

            action_cmd = action_map[action]
            task_name = self.task_name_var.get().strip()

            if not task_name:
                messagebox.showerror("错误", "请输入任务名称")
                return

            if self.mode_var.get() == "倒计时":
                minutes = float(self.minutes_var.get())
                if minutes <= 0:
                    messagebox.showerror("错误", "请输入正数分钟值")
                    return
                seconds = int(minutes * 60)
                os.system(f"shutdown {action_cmd} /t {seconds} /c \"{task_name}\"")
                self.status_var.set(f"已设置 {minutes} 分钟后{action}")
            else:  # 指定时间模式
                target_time = f"{self.date_var.get()} {self.time_var.get()}"
                try:
                    target_dt = datetime.datetime.strptime(target_time, "%Y-%m-%d %H:%M")
                except ValueError:
                    messagebox.showerror("错误", "日期或时间格式错误!\n正确格式: YYYY-MM-DD 和 HH:MM")
                    return

                now = datetime.datetime.now()
                if target_dt < now:
                    messagebox.showerror("错误", "指定的时间已过去，请设置未来时间")
                    return

                delta = target_dt - now
                seconds = int(delta.total_seconds())
                os.system(f"shutdown {action_cmd} /t {seconds} /c \"{task_name}\"")
                self.status_var.set(f"已设置在 {target_time} {action}")

            # 保存任务
            self.tasks.append({
                "name": task_name,
                "type": "单次",
                "action": action,
                "time": target_time if self.mode_var.get() == "指定时间" else f"{minutes}分钟后",
                "timestamp": time.time() + seconds
            })
            self.update_task_list()

        except Exception as e:
            messagebox.showerror("错误", f"发生错误: {str(e)}")

    def create_recurring_task(self):
        """创建计划任务"""
        try:
            action_map = {
                "关机": "shutdown /s /f",
                "重启": "shutdown /r /f",
                "休眠": "shutdown /h"
            }

            action = self.recur_action_var.get()
            if action not in action_map:
                messagebox.showerror("错误", "不支持的操作类型")
                return

            task_name = self.recur_task_name_var.get().strip()
            if not task_name:
                messagebox.showerror("错误", "请输入任务名称")
                return

            frequency = self.frequency_var.get()
            task_time = self.recur_time_var.get()

            # 验证时间格式
            try:
                datetime.datetime.strptime(task_time, "%H:%M")
            except ValueError:
                messagebox.showerror("错误", "时间格式错误!\n正确格式: HH:MM")
                return

            # 创建计划任务
            command = action_map[action]
            task_cmd = (
                f'schtasks /create /tn "AutoScheduler\\{task_name}" /tr "{command}" '
                f'/sc {self.get_schedule_type(frequency)} /st {task_time} /f'
            )

            result = subprocess.run(task_cmd, shell=True, capture_output=True, text=True)

            if result.returncode == 0:
                self.status_var.set(f"计划任务 '{task_name}' 创建成功")
                self.tasks.append({
                    "name": task_name,
                    "type": "计划",
                    "action": action,
                    "schedule": frequency,
                    "time": task_time,
                    "task_path": f"AutoScheduler\\{task_name}"
                })
                self.update_task_list()
            else:
                messagebox.showerror("错误", f"创建计划任务失败:\n{result.stderr}")

        except Exception as e:
            messagebox.showerror("错误", f"发生错误: {str(e)}")

    def get_schedule_type(self, frequency):
        """获取计划任务类型对应的参数"""
        schedule_map = {
            "每天": "DAILY",
            "每周": "WEEKLY",
            "每月": "MONTHLY",
            "启动时": "ONSTART",
            "登录时": "ONLOGON"
        }
        return schedule_map.get(frequency, "DAILY")

    def delete_recurring_task(self):
        """删除选中的计划任务"""
        selected = self.task_tree.selection()
        if not selected:
            messagebox.showwarning("警告", "请先在任务管理中选择一个计划任务")
            return

        item = self.task_tree.item(selected[0])
        task_name = item['values'][0]
        task_type = item['values'][1]

        if task_type != "计划":
            messagebox.showwarning("警告", "只能删除计划任务")
            return

        # 查找任务路径
        task_path = ""
        for task in self.tasks:
            if task['name'] == task_name and task['type'] == "计划":
                task_path = task.get('task_path', f"AutoScheduler\\{task_name}")
                break

        if not task_path:
            messagebox.showerror("错误", "找不到任务路径")
            return

        # 删除任务
        delete_cmd = f'schtasks /delete /tn "{task_path}" /f'
        result = subprocess.run(delete_cmd, shell=True, capture_output=True, text=True)

        if result.returncode == 0:
            self.status_var.set(f"计划任务 '{task_name}' 已删除")
            # 从任务列表中移除
            self.tasks = [t for t in self.tasks if not (t['name'] == task_name and t['type'] == "计划")]
            self.update_task_list()
        else:
            messagebox.showerror("错误", f"删除计划任务失败:\n{result.stderr}")

    def cancel_task(self):
        """取消关机/重启任务"""
        os.system("shutdown /a")
        self.status_var.set("已取消所有关机/重启计划")

        # 从任务列表中移除所有单次任务
        self.tasks = [t for t in self.tasks if t['type'] != "单次"]
        self.update_task_list()

    def execute_now(self):
        """立即执行选中的操作"""
        action = self.action_var.get()
        action_map = {
            "关机": "/s /f /t 0",
            "重启": "/r /f /t 0",
            "休眠": "/h"
        }

        if action in action_map:
            if messagebox.askyesno("确认", f"确定要立即{action}吗？"):
                os.system(f"shutdown {action_map[action]}")
                self.status_var.set(f"正在执行{action}...")

    def load_tasks(self):
        """加载任务列表"""
        self.tasks = []

        # 尝试查询计划任务
        try:
            task_query = 'schtasks /query /fo list /v'
            result = subprocess.run(task_query, shell=True, capture_output=True, text=True)

            if result.returncode == 0:
                lines = result.stdout.splitlines()
                task_info = {}

                for line in lines:
                    if line.startswith("任务名:"):
                        task_name = line.split(":", 1)[1].strip()
                        if "\\" in task_name:
                            folder, name = task_name.split("\\", 1)
                            if folder == "AutoScheduler":
                                task_info = {"name": name, "type": "计划", "task_path": task_name}
                    elif line.startswith("状态:") and task_info:
                        status = line.split(":", 1)[1].strip()
                    elif line.startswith("计划:") and task_info:
                        schedule = line.split(":", 1)[1].strip()
                        task_info['schedule'] = schedule
                    elif line.startswith("下次运行时间:") and task_info:
                        next_run = line.split(":", 1)[1].strip()
                        task_info['next_run'] = next_run
                        self.tasks.append(task_info)
                        task_info = {}
        except:
            pass

        self.update_task_list()

    def update_task_list(self):
        """更新任务列表显示"""
        # 清除现有列表
        for item in self.task_tree.get_children():
            self.task_tree.delete(item)

        # 添加任务到列表
        for task in self.tasks:
            values = (
                task.get('name', ''),
                task.get('type', ''),
                task.get('action', ''),
                task.get('schedule', task.get('time', '')),
                task.get('next_run', task.get('timestamp', ''))
            )
            self.task_tree.insert("", "end", values=values)

    def export_tasks(self):
        """导出任务到文件"""
        try:
            filename = simpledialog.askstring("导出任务", "输入文件名:", parent=self.root)
            if not filename:
                return

            if not filename.endswith('.json'):
                filename += '.json'

            with open(filename, 'w') as f:
                json.dump(self.tasks, f, indent=2)

            self.status_var.set(f"任务已导出到 {filename}")
        except Exception as e:
            messagebox.showerror("错误", f"导出失败: {str(e)}")

    def import_tasks(self):
        """从文件导入任务"""
        try:
            filename = simpledialog.askstring("导入任务", "输入文件名:", parent=self.root)
            if not filename:
                return

            if not os.path.exists(filename):
                messagebox.showerror("错误", "文件不存在")
                return

            with open(filename, 'r') as f:
                imported_tasks = json.load(f)

            self.tasks.extend(imported_tasks)
            self.update_task_list()
            self.status_var.set(f"已从 {filename} 导入任务")
        except Exception as e:
            messagebox.showerror("错误", f"导入失败: {str(e)}")

    def create_shortcut(self):
        """创建桌面快捷方式"""
        try:
            desktop = winshell.desktop()
            shortcut_path = os.path.join(desktop, "定时任务管理器.lnk")

            target = sys.executable
            w_dir = os.path.dirname(sys.executable)

            shell = win32com.client.Dispatch("WScript.Shell")
            shortcut = shell.CreateShortCut(shortcut_path)
            shortcut.TargetPath = target
            shortcut.Arguments = f'"{sys.argv[0]}"'
            shortcut.WorkingDirectory = w_dir
            shortcut.IconLocation = sys.executable
            shortcut.save()

            self.status_var.set("桌面快捷方式已创建")
        except Exception as e:
            messagebox.showerror("错误", f"创建快捷方式失败: {str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = AdvancedShutdownScheduler(root)

    # 添加图标（可选）
    try:
        # 使用内置图标作为示例
        from tkinter import PhotoImage

        icon = PhotoImage(file=sys.argv[0] + ".ico")
        root.iconphoto(False, icon)
    except:
        pass

    root.mainloop()