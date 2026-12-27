"""Read-only import for trusted binary presentations and workbooks."""
from pathlib import Path
from tempfile import TemporaryDirectory
import shutil
import sys
from contextlib import ExitStack, contextmanager


@contextmanager
def cleanup():
    """Attempt every cleanup step, retaining any original conversion error."""
    with ExitStack() as stack:
        def defer(fn, *args, **kwargs):
            def run():
                failed = sys.exc_info()[0] is not None
                try:
                    fn(*args, **kwargs)
                except Exception:
                    if not failed:
                        raise
            stack.callback(run)
        yield defer


def configure(defer, app, **settings):
    for key, value in settings.items():
        defer(setattr, app, key, getattr(app, key))
        setattr(app, key, value)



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
            with cleanup() as defer:
                def quit_private():
                    if not docs.Count and not app.Visible:
                        app.Quit()
                defer(quit_private)
                configure(defer, app, AutomationSecurity=3, DisplayAlerts=1 if ppt else False)
                if ppt:
                    doc = docs.Open(str(snapshot), -1, 0, 0)
                else:
                    configure(defer, app, EnableEvents=False)
                    doc = docs.Open(str(snapshot), ReadOnly=True, UpdateLinks=0,
                                    AddToMru=False, Password="", IgnoreReadOnlyRecommended=True)
                defer(doc.Close, *(() if ppt else (False,)))
                if doc.HasVBProject:
                    raise ValueError("Macro-enabled inputs are unsupported")
                if ppt:
                    doc.SaveAs(str(output), 24)
                else:
                    doc.SaveAs(str(output), FileFormat=51, AddToMru=False)
        except pythoncom.com_error as exc:
            raise ValueError(f"{name} could not convert the legacy file: {exc}") from exc
        finally:
            doc = docs = app = None
            pythoncom.CoUninitialize()
        return output.read_bytes()
