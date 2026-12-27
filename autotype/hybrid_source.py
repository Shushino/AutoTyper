"""Prepare Hybrid source files, including safe legacy ``.doc`` conversion."""

from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from tempfile import TemporaryDirectory

from .hybrid_word import HybridWordError
from .word import _load_active_object


@dataclass(slots=True)
class PreparedHybridSource:
    original_path: Path
    path: Path
    _temporary_directory: TemporaryDirectory[str] | None = None

    @property
    def converted_legacy_doc(self) -> bool:
        return self._temporary_directory is not None

    def cleanup(self) -> None:
        if self._temporary_directory is not None:
            self._temporary_directory.cleanup()
            self._temporary_directory = None


def prepare_hybrid_source(source_path: Path) -> PreparedHybridSource:
    source = source_path.expanduser().resolve()
    if not source.is_file():
        raise HybridWordError(f"Hybrid input file does not exist: {source}")
    if source.suffix.lower() == ".docx":
        return PreparedHybridSource(source, source)
    if source.suffix.lower() != ".doc":
        raise HybridWordError("Hybrid mode accepts .docx and legacy .doc files only.")
    if os.name != "nt":
        raise HybridWordError("Legacy .doc Hybrid input requires Windows and an already-running Microsoft Word.")
    temporary_directory = TemporaryDirectory(prefix="autotype-legacy-")
    target = Path(temporary_directory.name) / "converted.docx"
    try:
        try:
            application = (_load_active_object())("Word.Application")
            # Word may return an existing document from Open. Never SaveAs
            # or close a window owned by the user, even for a dry run.
            documents = application.Documents
            for index in range(1, documents.Count + 1):
                existing = documents.Item(index)
                if existing.Path and Path(existing.FullName).resolve() == source:
                    raise HybridWordError("The legacy source is already open. Close it before conversion.")
            import shutil
            from .office_legacy import cleanup, configure
            snapshot = target.with_name("snapshot.doc")
            shutil.copyfile(source, snapshot)
            with cleanup() as defer:
                configure(defer, application, AutomationSecurity=3, DisplayAlerts=0)
                opened = documents.Open(str(snapshot), ReadOnly=True, AddToRecentFiles=False,
                                        Visible=False, PasswordDocument="")
                defer(opened.Close, SaveChanges=0)
                if opened.HasVBProject:
                    raise HybridWordError("Macro-enabled documents are unsupported")
                opened.SaveAs2(str(target), FileFormat=12, AddToRecentFiles=False)
        except HybridWordError:
            raise
        except Exception as exc:
            raise HybridWordError(
                "Could not convert the legacy .doc source. Open Microsoft Word normally and retry."
            ) from exc
        if not target.is_file():
            raise HybridWordError("Microsoft Word did not produce a temporary .docx conversion.")
        return PreparedHybridSource(source, target, temporary_directory)
    except Exception:
        temporary_directory.cleanup()
        raise
