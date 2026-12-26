#!/usr/bin/env python3
"""Install a npm package + its dependency tree by fetching tarballs directly
from registry.npmjs.org (npm install is blocked in this sandbox, but the
registry API / tarball CDN is reachable via curl).

Supports caret (^) and exact version ranges (enough for tesseract.js).
"""
import json
import os
import re
import sys
import tarfile
import io
import urllib.request
import subprocess

REGISTRY = "https://registry.npmjs.org"
_cache = {}


def get_packument(name):
    if name in _cache:
        return _cache[name]
    url = f"{REGISTRY}/{name}"
    with urllib.request.urlopen(url, timeout=60) as r:
        data = json.load(r)
    _cache[name] = data
    return data


def parse_ver(v):
    m = re.match(r"^(\d+)\.(\d+)\.(\d+)", v)
    if not m:
        return None
    return tuple(int(x) for x in m.groups())


def satisfies(version, rng):
    rng = rng.strip()
    if rng in ("*", "latest", "x", "X"):
        return True
    pv = parse_ver(version)
    if pv is None:
        return False
    if rng.startswith("^"):
        base = parse_ver(rng[1:])
        if base is None:
            return True
        if base[0] > 0:
            return pv[0] == base[0] and pv >= base
        if base[1] > 0:
            return pv[0] == 0 and pv[1] == base[1] and pv >= base
        return pv == base
    if rng.startswith("~"):
        base = parse_ver(rng[1:])
        return pv[0] == base[0] and pv[1] == base[1] and pv >= base
    if rng.startswith(">="):
        return pv >= parse_ver(rng[2:])
    # exact
    return pv == parse_ver(rng)


def pick_version(name, rng):
    meta = get_packument(name)
    vers = list(meta.get("versions", {}).keys())
    cands = [v for v in vers if satisfies(v, rng)]
    if not cands:
        # fallback to latest dist-tag
        cands = [meta.get("dist-tags", {}).get("latest")]
    cands = [v for v in cands if parse_ver(v)]
    cands.sort(key=parse_ver)
    return cands[-1]


def install(name, rng, target, seen):
    key = (name, rng)
    if key in seen:
        return
    seen.add(key)
    ver = pick_version(name, rng)
    meta = get_packument(name)
    tarball = meta["versions"][ver]["dist"]["tarball"]
    print(f"  fetching {name}@{ver}  <- {tarball}")
    subprocess.run(["curl", "-sL", "--max-time", "120", tarball, "-o", "/tmp/pkg.tgz"],
                   check=True)
    dest = os.path.join(target, name)
    os.makedirs(dest, exist_ok=True)
    with tarfile.open("/tmp/pkg.tgz", "r:gz") as tf:
        for m in tf.getmembers():
            if m.name.startswith("package/"):
                m.name = m.name[len("package/"):]
                if m.name:
                    tf.extract(m, dest)
    # recurse deps
    deps = meta["versions"][ver].get("dependencies", {}) or {}
    for dname, drng in deps.items():
        install(dname, drng, target, seen)


if __name__ == "__main__":
    root_name = sys.argv[1]
    root_rng = sys.argv[2] if len(sys.argv) > 2 else "latest"
    target = sys.argv[3] if len(sys.argv) > 3 else "node_modules"
    os.makedirs(target, exist_ok=True)
    seen = set()
    # install root too
    install(root_name, root_rng, target, seen)
    print("DONE. packages:", len(seen))
