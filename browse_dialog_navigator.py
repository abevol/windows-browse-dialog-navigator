# -*- coding: utf-8 -*-
"""
Ctrl+L 快速导航 Windows “浏览文件夹”对话框
依赖:
pip install pywinauto pyperclip keyboard pywin32
"""

import os
import re
import time
import win32com.client
import pyperclip
import keyboard
from pywinauto import Application, findwindows
from pywinauto.controls.common_controls import TreeViewWrapper

# 新增常量定义
SSF_DESKTOP = 0
SSF_DRIVES = 17  # 即 "此电脑"

def get_special_folder_name(csidl: int, fallback: str) -> str:
    """
    获取特殊文件夹的本地化显示名称
    :param csidl: Windows Shell 特殊文件夹 ID
    :param fallback: 获取失败时的默认名称
    """
    try:
        shell = win32com.client.Dispatch("Shell.Application")
        folder = shell.Namespace(csidl)
        if folder:
            # folder.Title 返回的就是本地化名称，例如 "桌面" 或 "Desktop"
            return folder.Title
    except Exception as e:
        print(f"[Warning] 获取特殊文件夹名称失败 (CSIDL={csidl}): {e}")
    return fallback

# ----------------------------
def get_localized_dirname(path: str) -> str:
    """通过 Shell 对象获取路径的本地化显示名（含详细日志，尽量覆盖盘符/普通目录）"""
    print(f"[get_localized_dirname] 输入路径: {path!r}")
    try:
        shell = win32com.client.Dispatch("Shell.Application")
    except Exception as e:
        print(f"[get_localized_dirname] 无法创建 Shell 对象: {e}")
        # 最后退回到 basename
        fallback = os.path.basename(path.rstrip("\\/")) or path
        print(f"[get_localized_dirname] 输出结果: {fallback} (fallback)")
        return fallback

    # 规范化去除末尾斜杠，便于判断
    p = path.rstrip("\\/")
    if not p:
        print(f"[get_localized_dirname] 输出结果: '' (空路径)")
        return ""

    # 检查是否为驱动器根 (如 'C:\\' -> p 可能为 'C:' 或 'C:\')
    drive, tail = os.path.splitdrive(p)
    base = os.path.basename(p)
    try:
        # 驱动器根（tail 为空或等于反斜杠）
        if tail == "" or tail == "\\" or (drive and base == drive.rstrip(":")):
            # 尝试直接用 Namespace 获取驱动器（确保带反斜杠）
            drv_path = (drive + "\\") if drive else p
            folder = shell.Namespace(drv_path)
            if folder:
                try:
                    # 优先尝试 folder.Self.Name（通常为卷标本地化）
                    name = getattr(folder.Self, "Name", None)
                    if not name:
                        # 备用：folder.Title 或直接返回 drive
                        name = getattr(folder, "Title", None)
                    result = name or drv_path
                    print(f"[get_localized_dirname] 输出结果: {result} (驱动器根)")
                    return result
                except Exception as e:
                    print(f"[get_localized_dirname] 读取驱动器信息异常: {e}")
                    return drv_path
            else:
                print(f"[get_localized_dirname] Namespace 未找到驱动器: {drv_path!r}")
                return drv_path

        # 普通目录：使用父目录的 Namespace，然后 ParseName 子项
        parent = os.path.dirname(p)
        folder = shell.Namespace(parent)
        if not folder:
            print(f"[get_localized_dirname] Namespace 未找到父目录: {parent!r}，返回 base: {base}")
            result = base
            print(f"[get_localized_dirname] 输出结果: {result} (未找到父目录)")
            return result

        try:
            item = folder.ParseName(base)
        except Exception as e:
            print(f"[get_localized_dirname] ParseName 异常: {e}")
            item = None

        if not item:
            print(f"[get_localized_dirname] ParseName 未找到: {base!r}，返回 base")
            result = base
            print(f"[get_localized_dirname] 输出结果: {result} (未找到子项)")
            return result

        try:
            localized_name = folder.GetDetailsOf(item, 0)
        except Exception as e:
            print(f"[get_localized_dirname] GetDetailsOf 异常: {e}")
            localized_name = None

        result = localized_name or base
        print(f"[get_localized_dirname] 输出结果: {result}")
        return result

    except Exception as e:
        print(f"[get_localized_dirname] 未知异常: {e}")
        fallback = os.path.basename(path.rstrip("\\/")) or path
        print(f"[get_localized_dirname] 输出结果: {fallback} (fallback)")
        return fallback

# ----------------------------
def split_path_segments(path: str):
    """
    把 Windows 路径拆分成用于匹配 TreeView 的段
    """
    path = path.strip()
    if not path:
        return []

    # === 优化点：动态获取顶层节点名称 ===
    # 默认值给英文，通用性好一点，或者维持中文
    desktop_name = get_special_folder_name(SSF_DESKTOP, "Desktop")
    computer_name = get_special_folder_name(SSF_DRIVES, "This PC")
    
    # 盘符路径（例如 C:\...）
    m = re.match(r"^([A-Za-z]:)\\(.*)", path)
    if m:
        drive = m.group(1).upper() + "\\"
        rest_parts = [p for p in m.group(2).split("\\") if p]
        drive_display = get_localized_dirname(drive) or drive

        segments = []
        # 使用动态获取的名称
        segments.append({'display': desktop_name, 'fs_path': None})
        segments.append({'display': computer_name, 'fs_path': None})
        segments.append({'display': drive_display, 'fs_path': drive})

        cur = drive
        for p in rest_parts:
            cur = os.path.join(cur, p)
            segments.append({'display': p, 'fs_path': cur})

        return segments

    # 非盘符路径（UNC 等处理）
    if path.startswith(r"\\"):
        parts = [p for p in path.strip("\\").split("\\") if p]
        # 使用动态获取的名称
        segments = [
            {'display': desktop_name, 'fs_path': None}, 
            {'display': computer_name, 'fs_path': None}
        ]
        if len(parts) >= 2:
            unc_root = f"\\\\{parts[0]}\\{parts[1]}\\"
            root_display = get_localized_dirname(unc_root) or unc_root
            segments.append({'display': root_display, 'fs_path': unc_root})
            cur = unc_root
            for p in parts[2:]:
                cur = os.path.join(cur, p)
                segments.append({'display': p, 'fs_path': cur})
        else:
            segments.append({'display': path, 'fs_path': path})
        return segments

    # 其它相对路径
    parts = [p for p in re.split(r"[\\/]", path) if p]
    # 使用动态获取的名称
    segments = [
        {'display': desktop_name, 'fs_path': None}, 
        {'display': computer_name, 'fs_path': None}
    ]
    cur = ""
    for p in parts:
        cur = os.path.join(cur, p) if cur else p
        segments.append({'display': p, 'fs_path': cur})
    return segments

# ----------------------------
def find_browse_dialog():
    """
    查找包含 'SHBrowseForFolder ShellNameSpace Control' 的对话框句柄。
    该控件是 Windows 浏览文件夹对话框的特征控件，语言无关。
    :return: 窗口句柄 (hwnd) 或 None
    """
    # 1. 查找所有标准对话框类名 #32770
    candidate_windows = findwindows.find_elements(class_name="#32770")
    
    print(f"[Search] 扫描到 {len(candidate_windows)} 个候选窗口...")
    
    for e in candidate_windows:
        try:
            # 使用 backend='win32' 连接，速度较快
            app_temp = Application(backend="win32").connect(handle=e.handle)
            dlg_temp = app_temp.window(handle=e.handle)
            
            # 2. 检查是否存在特征容器控件
            # timeout=0 表示立即返回结果不等待
            if dlg_temp.child_window(class_name="SHBrowseForFolder ShellNameSpace Control").exists(timeout=0):
                print(f"[Match] 找到目标窗口: '{e.name}' (Handle: {e.handle})")
                return e.handle
        except Exception:
            # 忽略无法连接的窗口（可能是权限问题或窗口已销毁）
            continue
            
    return None

# ----------------------------
def navigate_in_browse_dialog():
    path = pyperclip.paste().strip()
    if not path:
        print("剪贴板为空")
        return
    print(f"[+] 剪贴板路径: {path}")

    segments = split_path_segments(path)
    if not segments:
        print("路径解析失败")
        return

    try:
        # === 1. 查找窗口 ===
        target_hwnd = find_browse_dialog()
        
        if not target_hwnd:
            print("❌ 未找到 '浏览文件夹' 对话框 (请确保对话框已打开)")
            return

        # === 2. 连接并获取 TreeView 对象 ===
        app = Application(backend="win32").connect(handle=target_hwnd)
        dlg = app.window(handle=target_hwnd)

        # 通过明确的容器层级获取 TreeView，避免误匹配其他树状控件
        tree = dlg.window(class_name="SHBrowseForFolder ShellNameSpace Control") \
                  .child_window(class_name="SysTreeView32") \
                  .wrapper_object()
                  
        if not isinstance(tree, TreeViewWrapper):
            print("未找到 TreeViewWrapper")
            return

        # === 3. 遍历节点 (逻辑不变) ===
        node = None

        for i, seginfo in enumerate(segments):
            seg_raw = seginfo['display']
            seg_fs = seginfo['fs_path']  # 可能为 None 或实际路径
            print(f"\n--- [Step {i}] 处理路径段: {seg_raw!r} (fs_path={seg_fs!r}) ---")

            if node is None:
                candidates = tree.roots()
            else:
                node.expand()
                time.sleep(0.12)
                candidates = node.children()

            # 如果有 fs_path（即可确定实际路径），用 get_localized_dirname 获取本地化显示名；否则直接用 display 字段
            if seg_fs:
                print(f"[DEBUG] 计算本地化显示名，真实路径: {seg_fs}")
                seg_display = get_localized_dirname(seg_fs)
                # 若返回空，则退回到原始段名
                if not seg_display:
                    seg_display = seg_raw
            else:
                seg_display = seg_raw

            print(f"[DEBUG] seg_display = {seg_display!r}")

            # 遍历候选节点并匹配
            found = None
            for c in candidates:
                try:
                    txt = c.text()
                except Exception:
                    continue
                if not txt:
                    continue
                print(f"[Candidate] {txt!r}")
                # 精确匹配或包含匹配（忽略大小写）
                if txt.strip().lower() == seg_display.strip().lower():
                    found = c
                    break

            if not found:
                print(f"❌ 未找到路径段: {seg_display!r}")
                return

            print(f"✅ 找到节点: {seg_display!r}")
            node = found

        # 选中最终节点
        if node:
            node.ensure_visible()
            node.select()
            print(f"\n✅ 已导航到: {path}")
        else:
            print("\n❌ 未能选中节点")

    except Exception as e:
        print(f"导航过程发生异常: {e}")

# ----------------------------
def main():
    print("运行中：Ctrl+L 导航 '浏览文件夹' 对话框路径")
    print("按 Ctrl+Break 退出")
    keyboard.add_hotkey("ctrl+l", navigate_in_browse_dialog)
    keyboard.wait()

# ----------------------------
if __name__ == "__main__":
    main()
