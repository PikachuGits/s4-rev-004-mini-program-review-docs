#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Read-only audit of documented routes against the final WeChat app.json.

Usage: .venv/bin/python scripts/check_app_json.py /path/to/final/app.json
The source app.json is not included in this public documentation repository.
"""

import argparse
import json
import os
import sys
from typing import Any

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))

import content as C


def normalize_route(value: Any) -> str | None:
    if not isinstance(value, str):
        return None
    route = value.replace("\\", "/").strip().strip("/")
    return route or None


def collect_routes(app_json: dict[str, Any]) -> set[str]:
    """Collect root and subpackage pages from common app.json structures."""
    routes: set[str] = set()

    def add_pages(pages: Any, prefix: str = "") -> None:
        if not isinstance(pages, list):
            return
        root = normalize_route(prefix) if prefix else ""
        for item in pages:
            raw = item.get("path") if isinstance(item, dict) else item
            page = normalize_route(raw)
            if page:
                routes.add("/".join(part for part in (root, page) if part))

    add_pages(app_json.get("pages"))
    packages = []
    for key in ("subPackages", "subpackages"):
        value = app_json.get(key, [])
        if isinstance(value, list):
            packages.extend(value)
    for package in packages:
        if not isinstance(package, dict):
            continue
        add_pages(package.get("pages"), package.get("root", ""))
    return routes


def compare_routes(actual: set[str], expected: set[str]) -> tuple[set[str], set[str]]:
    """Return missing expected routes and extra routes found in app.json."""
    return expected - actual, actual - expected


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("app_json", help="absolute or relative path to the final app.json")
    args = parser.parse_args(argv)
    try:
        with open(args.app_json, "r", encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, json.JSONDecodeError) as exc:
        print(f"ERROR: cannot read app.json: {exc}", file=sys.stderr)
        return 2
    if not isinstance(data, dict):
        print("ERROR: app.json root must be a JSON object", file=sys.stderr)
        return 2

    expected = {normalize_route(page[2]) for page in C.PAGES}
    expected.discard(None)
    actual = collect_routes(data)
    missing, extra = compare_routes(actual, expected)

    print(f"Source: {os.path.basename(args.app_json)}")
    print(f"Documented routes: {len(expected)}")
    print(f"Registered routes: {len(actual)}")
    for page in C.PAGES:
        route = normalize_route(page[2])
        state = "REGISTERED" if route in actual else "MISSING"
        print(f"{state}\t{route}")
    if extra:
        print(f"Additional registered routes: {len(extra)}")
    if missing:
        print(f"RESULT: FAIL — {len(missing)} documented route(s) are not registered.")
        return 1
    print("RESULT: PASS — all documented routes are registered.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
