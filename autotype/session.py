"""Studio queue journal. Document content remains in the original files."""
import hashlib
import json
import os
from pathlib import Path
import tempfile

from .storage import replace_state


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


class Session:
    def __init__(self, path):
        self.path = path
        self.data = None
        self.lease = None

    def acquire(self):
        """Allow only one live queue writer. The OS releases this on a crash."""
        if self.lease is not None:
            return
        self.path.parent.mkdir(parents=True, exist_ok=True)
        handle = self.path.with_suffix(".lock").open("a+b")
        try:
            handle.seek(0)
            if os.name == "nt":
                import msvcrt
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError as exc:
            handle.close()
            raise ValueError("Another Studio window is running this queue.") from exc
        self.lease = handle

    def release(self):
        if self.lease is not None:
            self.lease.close()
            self.lease = None

    def write(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(dir=self.path.parent) as directory:
            candidate = Path(directory) / "queue.json"
            with candidate.open("w", encoding="utf-8") as stream:
                json.dump(self.data, stream)
                stream.flush()
                os.fsync(stream.fileno())
            replace_state(candidate, self.path)

    def begin(self, items, values, review, name, manual, *, draft=False):
        self.data = dict(version=1, jobs=[[str(a.absolute()), str(b.absolute())] for a, b in items],
                         index=0, values=values, review=review, name=name, manual=manual,
                         draft=draft, active=False, receipt=None)
        self.write()

    def load(self):
        data = json.loads(self.path.read_text(encoding="utf-8"))
        if (not isinstance(data, dict) or data.get("version") != 1
                or not isinstance(data.get("jobs"), list) or not data["jobs"]
                or type(data.get("index")) is not int or not 0 <= data["index"] <= len(data["jobs"])
                or type(data.get("draft", False)) is not bool
                or not isinstance(data.get("values"), dict)
                or not all(isinstance(v, str) for v in data["values"].values())
                or not isinstance(data.get("name"), str)
                or any(type(data.get(k)) is not bool for k in ("active", "manual", "review"))
                or not all(isinstance(pair, list) and len(pair) == 2 and
                           all(isinstance(p, str) and Path(p).is_absolute() for p in pair)
                           for pair in data["jobs"])):
            raise ValueError("Invalid Studio queue file")
        self.data = data
        # A shutdown can occur between atomic publication and cursor advancement.
        if data.get("receipt") and data["index"] < len(data["jobs"]):
            output = Path(data["jobs"][data["index"]][1])
            if output.is_file() and digest(output) == data["receipt"]:
                checkpoint = output.with_suffix(".atstate")
                expected = data.get("checkpoint_digest")
                self.advance()
                if expected and checkpoint.is_file() and digest(checkpoint) == expected:
                    checkpoint.unlink(missing_ok=True)
        return self.data

    def started(self):
        self.data["active"] = True
        self.write()

    def publishing(self, candidate, checkpoint_digest=None):
        self.data["checkpoint_digest"] = checkpoint_digest
        self.data["receipt"] = digest(candidate)
        self.write()

    def advance(self):
        self.data.update(index=self.data["index"] + 1, receipt=None, checkpoint_digest=None, active=False, manual=False)
        self.write()

    def clear(self):
        self.path.unlink(missing_ok=True)
        self.data = None
