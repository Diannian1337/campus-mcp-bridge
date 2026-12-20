"""Install Microsoft's official Graph authentication module locally without admin rights."""
from __future__ import annotations

import hashlib
import io
import json
from pathlib import Path
import urllib.request
import zipfile

VERSION = "2.41.2"
PACKAGE_URL = f"https://www.powershellgallery.com/api/v2/package/Microsoft.Graph.Authentication/{VERSION}"


def ensure_graph_module(app_dir: Path, log=print) -> Path:
    module = app_dir / "modules" / "Microsoft.Graph.Authentication" / VERSION
    manifest = module / "Microsoft.Graph.Authentication.psd1"
    receipt = module / "package-receipt.json"
    if manifest.exists() and receipt.exists():
        return manifest
    log("Downloading Microsoft Graph Authentication module into the local app directory...")
    request = urllib.request.Request(PACKAGE_URL, headers={"User-Agent": "OutlookMCPBridge/1.0"})
    with urllib.request.urlopen(request, timeout=90) as response:
        data = response.read(100 * 1024 * 1024 + 1)
    if len(data) > 100 * 1024 * 1024:
        raise RuntimeError("Downloaded Microsoft Graph module exceeded the expected size limit.")
    module.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(io.BytesIO(data)) as package:
        for entry in package.infolist():
            target = (module / entry.filename).resolve()
            if not target.is_relative_to(module.resolve()):
                raise RuntimeError("Module package contains an unsafe extraction path.")
            if not entry.is_dir():
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(package.read(entry))
    if not manifest.is_file():
        raise RuntimeError("Microsoft Graph module download is incomplete.")
    receipt.write_text(
        json.dumps(
            {
                "version": VERSION,
                "source": PACKAGE_URL,
                "sha256": hashlib.sha256(data).hexdigest(),
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    log(f"Microsoft Graph Authentication {VERSION} is ready.")
    return manifest


if __name__ == "__main__":
    print(ensure_graph_module(Path(__file__).resolve().parent))
