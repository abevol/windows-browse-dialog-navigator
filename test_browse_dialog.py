import win32com.client

def select_directory_legacy():
    print("正在打开 '浏览文件夹' 对话框...")
    
    try:
        shell = win32com.client.Dispatch("Shell.Application")
        
        # BrowseForFolder 参数说明:
        # Hwnd: 父窗口句柄 (0 表示桌面)
        # Title: 提示文字
        # Options: 
        #    0 = 默认样式
        #    1 (BIF_RETURNONLYFSDIRS) = 仅返回文件系统目录
        #    64 (BIF_NEWDIALOGSTYLE) = 新样式(带新建文件夹按钮，可调整大小)
        # Root: 根目录 (0 表示桌面)
        folder = shell.BrowseForFolder(0, "请选择一个文件夹用于测试", 64, 0)
        
        if folder:
            # 获取 Self 对象以读取 Path 属性
            return folder.Self.Path
        else:
            return None
            
    except Exception as e:
        print(f"发生错误: {e}")
        return None

if __name__ == "__main__":
    path = select_directory_legacy()
    if path:
        print(f"✅ 你选择了: {path}")
    else:
        print("❌ 你取消了选择")