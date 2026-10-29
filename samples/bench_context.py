"""Timing and payload size for document_context vs document_outline.

    uv run python samples/bench_context.py --trials 5 --out "$env:TEMP/context.json"

The two workloads return different data, so this records them side by side and
never computes a ranking between them.
"""

import argparse
import hashlib
import json
import statistics
import sys
import time
from pathlib import Path

from word_mcp import inspect
from word_mcp.context import document_context
from word_mcp.session import ComWordSession


def timed(fn):
    started = time.perf_counter()
    payload = fn()
    elapsed = time.perf_counter() - started
    return elapsed * 1000, len(json.dumps(payload, default=str).encode("utf-8"))


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--fixture", default="samples/plain.docx")
    parser.add_argument("--trials", type=int, default=5)
    parser.add_argument("--out", default="")
    args = parser.parse_args()
    session = ComWordSession()
    try:
        session.pin(Path(args.fixture).name)
    except Exception as exc:  # noqa: BLE001 - a benchmark without Word is a skip, not a failure
        print(f"word-mcp bench: open {Path(args.fixture).name} first: {exc}", file=sys.stderr)
        return 2
    fixture = Path(session.pinned().path)
    report = {
        "fixture": str(fixture),
        "fixture_sha256": hashlib.sha256(fixture.read_bytes()).hexdigest(),
        "word_version": str(session.guard(lambda: session.app().Version)),
        "trials": args.trials,
        "workloads": {},
    }
    workloads = {
        # Whole operations run on the worker; no proxy escapes to this script.
        "context_markdown": lambda: session.call_operation(
            lambda: document_context(session, mode="markdown")
        ),
        "context_text": lambda: session.call_operation(
            lambda: document_context(session, mode="text")
        ),
        "outline": lambda: session.call_operation(
            lambda: inspect.document_outline(session)
        ),
    }
    for name, fn in workloads.items():
        samples, sizes = [], []
        for _ in range(2):
            timed(fn)  # warmups build the index/inventory caches
        for _ in range(args.trials):
            elapsed, size = timed(fn)
            samples.append(elapsed)
            sizes.append(size)
        report["workloads"][name] = {
            "samples_ms": samples,
            "median_ms": statistics.median(samples),
            "spread_ms": max(samples) - min(samples),
            "response_bytes": sizes[-1],
        }
    text = json.dumps(report, indent=2)
    if args.out:
        Path(args.out).write_text(text, encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
