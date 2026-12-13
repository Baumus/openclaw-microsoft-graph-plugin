"""Build-time only: purelib/platlib wheels for the pinned CPython and platform."""
import hashlib
import io
import zipfile
from pathlib import Path

for line in Path("/opt/graph/wheels.lock").read_text().splitlines():
    digest, url = line.split()
    if not url.startswith("https://files.pythonhosted.org/packages/"):
        raise ValueError(url)
    data = (Path("/opt/graph") / url.split("/")[-1]).read_bytes()
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError(url)
    with zipfile.ZipFile(io.BytesIO(data)) as wheel:
        # No console script or development header installation.
        for name in wheel.namelist():
            if not name.split("/")[0].endswith(".data"):
                wheel.extract(name, "/usr/local/lib/python3.13/dist-packages")
    (Path("/opt/graph") / url.split("/")[-1]).unlink()
