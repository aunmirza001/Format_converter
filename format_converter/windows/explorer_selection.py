from pathlib import Path


def selected_files_in_foreground_explorer() -> list[str]:
    import pythoncom
    import win32com.client
    import win32gui

    pythoncom.CoInitialize()
    try:
        foreground = win32gui.GetForegroundWindow()
        shell = win32com.client.Dispatch("Shell.Application")
        paths = []
        for window in shell.Windows():
            if int(window.HWND) != foreground:
                continue
            for item in window.Document.SelectedItems():
                path = Path(str(item.Path))
                if path.is_file():
                    paths.append(str(path))
            break
        return paths
    finally:
        pythoncom.CoUninitialize()
