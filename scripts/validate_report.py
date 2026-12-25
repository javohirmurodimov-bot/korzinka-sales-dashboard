"""Validate every PBIR JSON file of the report against its $schema (remote refs cached)."""
import glob
import json
import os
import sys
import urllib.request

from jsonschema import Draft7Validator
from referencing import Registry, Resource
from referencing.jsonschema import DRAFT7

sys.stdout.reconfigure(encoding="utf-8")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RP = os.path.join(ROOT, "powerbi", "Korzinka_Dashboard.Report", "definition")
CACHE = os.path.join(os.environ.get("TEMP", "."), "pbir_schema_cache")
os.makedirs(CACHE, exist_ok=True)


def fetch(uri):
    fn = os.path.join(CACHE, uri.replace("https://", "").replace("/", "_"))
    if not os.path.exists(fn):
        with urllib.request.urlopen(uri) as r:
            data = r.read()
        with open(fn, "wb") as f:
            f.write(data)
    with open(fn, encoding="utf-8-sig") as f:
        return json.load(f)


def retrieve(uri):
    return Resource.from_contents(fetch(uri), default_specification=DRAFT7)


registry = Registry(retrieve=retrieve)
errors = 0
files = glob.glob(os.path.join(RP, "**", "*.json"), recursive=True)
for path in files:
    with open(path, encoding="utf-8") as f:
        doc = json.load(f)
    sch = doc.get("$schema")
    if not sch:
        continue
    try:
        schema = fetch(sch)
    except Exception as e:  # schema not published
        print("SKIP (schema not found):", os.path.relpath(path, RP), sch.split("/definition/")[1])
        continue
    v = Draft7Validator(schema, registry=registry)
    errs = sorted(v.iter_errors(doc), key=lambda e: list(e.path))
    for e in errs[:5]:
        errors += 1
        print("ERR", os.path.relpath(path, RP), "->", "/".join(map(str, e.path)), ":", e.message[:300])
print(f"checked {len(files)} files, {errors} errors")
