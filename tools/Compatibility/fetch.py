"""Download the pinned public workbooks without checking any spreadsheets into Git."""
import concurrent.futures
import hashlib
import json
import re
import sys
import time
import urllib.request
from pathlib import Path

destination = Path(sys.argv[1])
destination.mkdir(parents=True, exist_ok=True)


def fetch(item):
    url = item["url"]
    if not re.fullmatch(r"https://raw\.githubusercontent\.com/[\w.-]+/[\w.-]+/[0-9a-f]{40}/.+\.xlsx", url):
        raise ValueError("Expected a workbook pinned to a GitHub commit")
    name = Path(url).name
    if not re.fullmatch(r"[\w.-]+\.xlsx", name):
        raise ValueError(name)
    for attempt in range(3):
        try:
            with urllib.request.urlopen(url, timeout=30) as response:
                data = response.read(250001)
            break
        except OSError:
            if attempt == 2:
                raise
            time.sleep(2 ** attempt)
    if len(data) > 250000 or hashlib.sha256(data).hexdigest() != item["sha256"]:
        raise ValueError("Fixture digest or size mismatch: " + name)
    (destination / name).write_bytes(data)
    return name


fixtures = json.loads(Path(__file__).with_name("fixtures.json").read_text())
with concurrent.futures.ThreadPoolExecutor(4) as pool:
    names = list(pool.map(fetch, fixtures))
if len(set(names)) != len(fixtures) or not names:
    raise ValueError("Empty fixture list or duplicate workbook names")
print(f"Verified {len(names)} XLSX fixtures")
