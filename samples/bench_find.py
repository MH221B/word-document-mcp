"""Interleaved benchmark for find_text's search and match description.

    uv run python samples/bench_find.py --fixture samples/plain.docx --trials 9

Each workload is warmed and then timed repeatedly. Word's own search supplies an
independent oracle, and every run's match texts are checked against it. The
dense-result text cache that this harness once compared was measured and removed;
there is no second variant left to toggle.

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


def one_run(session, workload, cold=False):
    if cold:
        session.invalidate_index()
    else:
        session.call_operation(lambda: session.index())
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
        help="drop the structure index before every run",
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

    for name, workload in WORKLOADS.items():
        times = []
        expected_positions, expected_texts = oracle(session, workload["text"], workload["limit"])
        for _ in range(2):  # warmups
            one_run(session, workload, args.cold)
        for _ in range(args.trials):
            elapsed, texts, payload_bytes = one_run(session, workload, args.cold)
            times.append(elapsed * 1000)
            assert texts == expected_texts, "find_all and Word's own search disagree"
        report["workloads"][name] = {
            "text": workload["text"],
            "matches": len(expected_texts),
            "oracle_positions": expected_positions,
            "oracle_match": expected_texts == texts,
            "response_bytes": payload_bytes,
            "times_ms": times,
            "median_ms": statistics.median(times),
            "spread_ms": max(times) - min(times),
        }

    text = json.dumps(report, indent=2)
    if args.out:
        Path(args.out).write_text(text, encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
