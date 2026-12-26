"""Read-only import for trusted binary presentations and workbooks."""
from pathlib import Path
from tempfile import TemporaryDirectory
import shutil


def convert(source):
    ppt = source.suffix.lower() == ".ppt"
    name = "PowerPoint" if ppt else "Excel"
    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError as exc:
        raise ValueError(f"Legacy conversion requires Windows, pywin32 and {name}") from exc
    with TemporaryDirectory() as directory:
        snapshot = Path(directory) / ("copy" + source.suffix)
        output = snapshot.with_suffix(".pptx" if ppt else ".xlsx")
        shutil.copyfile(source, snapshot)
        pythoncom.CoInitialize()
        try:
            app = DispatchEx(name + ".Application")
            docs = app.Presentations if ppt else app.Workbooks
            if app.Visible or docs.Count:
                raise ValueError(f"Cannot isolate {name}. Close it before legacy import.")
            security, alerts = app.AutomationSecurity, app.DisplayAlerts
            try:
                app.AutomationSecurity = 3
                app.DisplayAlerts = 1 if ppt else False
                if ppt:
                    doc = docs.Open(str(snapshot), -1, 0, 0)
                else:
                    app.EnableEvents = False
                    doc = docs.Open(str(snapshot), ReadOnly=True, UpdateLinks=0,
                                    AddToMru=False, Password="", IgnoreReadOnlyRecommended=True)
                try:
                    if doc.HasVBProject:
                        raise ValueError("Macro-enabled inputs are unsupported")
                    if ppt:
                        doc.SaveAs(str(output), 24)
                    else:
                        doc.SaveAs(str(output), FileFormat=51, AddToMru=False)
                finally:
                    if ppt:
                        doc.Close()
                    else:
                        doc.Close(False)
            finally:
                app.AutomationSecurity, app.DisplayAlerts = security, alerts
                if not ppt:
                    app.EnableEvents = True
                if not docs.Count and not app.Visible:
                    app.Quit()
        except pythoncom.com_error as exc:
            raise ValueError(f"{name} could not convert the legacy file: {exc}") from exc
        finally:
            pythoncom.CoUninitialize()
        return output.read_bytes()
