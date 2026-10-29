"""Interleaved A/B benchmark for find_text's dense-result text path.

    uv run python samples/bench_find.py --fixture samples/plain.docx --trials 9

The benchmark toggles `inspect.DENSE_TEXT_CACHE` between runs, alternating the
order every trial, so both variants see the same document and machine state.

The cache keys on the structure index, so a cold search never uses it. The run
therefore warms the index once before the trials (that is the configuration a
session is in after `document_outline`); `--cold` drops it before every run to
measure the path where the cache cannot help.

`--fixture` may be any open document. It is pinned by name, so a disposable
copy in a temp directory works and never touches a user document.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import statistics
import sys
import time
from pathlib import Path

from word_mcp import inspect
from word_mcp.session import ComWordSession


WORKLOADS = {
    "dense_near": {"text": "Total", "limit": 20},
    "far_single": {"text": "Second item", "limit": 1},
    "zero": {"text": "zzz-no-such-text-zzz", "limit": 20},
}


def oracle(session, text, limit):
    """Word's own search, independent of inspect.find_all, as positions and texts."""
    positions, texts = [], []
    cursor = 0
    while len(positions) < limit:
        rng = session.guard(
            lambda c=cursor: session.doc().Range(
                c, session.doc().Content.End
            )
        )
        if not session.guard(lambda r=rng: r.Find.Execute(FindText=text, Forward=True, Wrap=0)):
            break
        positions.append(int(session.guard(lambda r=rng: r.Start)))
        texts.append(str(session.guard(lambda r=rng: r.Text)))
        cursor = positions[-1] + max(1, len(text))
    return positions, texts


def one_run(session, workload, cache, cold=False):
    if cold:
        session.invalidate_index()
    inspect.DENSE_TEXT_CACHE = cache
    started = time.perf_counter()
    matches = session.call_operation(
        lambda: inspect.find_all(
            session, inspect.TargetSpec(text=workload["text"]),
            stop_after=workload["limit"],
        )
    )
    elapsed = time.perf_counter() - started
    payload = json.dumps([m.describe() for m in matches], default=str)
    return elapsed, [m.text for m in matches], len(payload.encode("utf-8"))


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--fixture", default="samples/plain.docx")
    parser.add_argument("--trials", type=int, default=9)
    parser.add_argument("--out", default="")
    parser.add_argument(
        "--cold", action="store_true",
        help="drop the structure index before every run, so the cache cannot help",
    )
    args = parser.parse_args()

    session = ComWordSession()
    try:
        session.pin(Path(args.fixture).name)
    except Exception as exc:  # noqa: BLE001 - a benchmark without Word is a skip, not a failure
        print(f"word-mcp bench: open {Path(args.fixture).name} in Word first: {exc}", file=sys.stderr)
        return 2
    fixture = Path(session.pinned().path)
    report = {
        "fixture": str(fixture),
        "fixture_sha256": hashlib.sha256(fixture.read_bytes()).hexdigest(),
        "content_end": int(session.guard(lambda: session.doc().Content.End)),
        "word_version": str(session.guard(lambda: session.app().Version)),
        "trials": args.trials,
        "index_warm": not args.cold,
        "workloads": {},
    }
    if not args.cold:
        # One warm index for the session, the state a caller reaches after
        # document_outline. The cache is keyed on that index.
        session.call_operation(lambda: session.index())

    for name, workload in WORKLOADS.items():
        before, after = [], []
        expected_positions, expected_texts = oracle(session, workload["text"], workload["limit"])
        for _ in range(2):  # warmups
            one_run(session, workload, False, args.cold)
            one_run(session, workload, True, args.cold)
        for index in range(args.trials):
            order = (False, True) if index % 2 == 0 else (True, False)
            for cache in order:
                elapsed, texts, payload_bytes = one_run(session, workload, cache, args.cold)
                (after if cache else before).append(elapsed * 1000)
            assert texts == expected_texts, "the two paths disagree on the matches"
        report["workloads"][name] = {
            "text": workload["text"],
            "matches": len(expected_texts),
            "oracle_positions": expected_positions,
            "oracle_match": expected_texts == texts,
            "response_bytes": payload_bytes,
            "before_ms": before,
            "after_ms": after,
            "before_median": statistics.median(before),
            "after_median": statistics.median(after),
            "before_spread_ms": max(before) - min(before),
            "after_spread_ms": max(after) - min(after),
            "ratio": statistics.median(after) / statistics.median(before),
        }

    dense = report["workloads"]["dense_near"]["ratio"]
    regressions = [
        v["ratio"] for k, v in report["workloads"].items() if k in ("far_single", "zero")
    ]
    report["gate"] = {
        "dense_improved": dense <= 0.90,
        "sparse_within_10_percent": all(ratio <= 1.10 for ratio in regressions),
    }
    report["gate"]["accepted"] = (
        report["gate"]["dense_improved"] and report["gate"]["sparse_within_10_percent"]
    )
    text = json.dumps(report, indent=2)
    if args.out:
        Path(args.out).write_text(text, encoding="utf-8")
    print(text)
    return 0 if report["gate"]["accepted"] else 1


if __name__ == "__main__":
    sys.exit(main())
