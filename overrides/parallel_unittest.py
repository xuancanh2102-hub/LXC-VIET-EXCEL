"""Run unittest modules in balanced, isolated CI shards.

The workflow starts one process per shard in a separate project copy. Tests from
the same Python module stay together to preserve module-level test assumptions.
"""
from __future__ import annotations

import argparse
import unittest


def iter_cases(suite):
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from iter_cases(item)
        else:
            yield item


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--shard-index", type=int, required=True)
    parser.add_argument("--shard-count", type=int, required=True)
    parser.add_argument("--repeat-count", type=int, default=3)
    args = parser.parse_args()

    if args.shard_count < 1 or not 0 <= args.shard_index < args.shard_count:
        parser.error("invalid shard index/count")
    if args.repeat_count < 1 or args.repeat_count > 20:
        parser.error("repeat-count must be between 1 and 20")

    discovered = unittest.defaultTestLoader.discover(
        start_dir="tests", pattern="test*.py"
    )
    by_module = {}
    for case in iter_cases(discovered):
        module = case.__class__.__module__
        by_module.setdefault(module, []).append(case)

    if not by_module:
        print("ERROR: unittest discovery found no tests.")
        return 2

    # Greedy load balancing by test count; keep each module in one shard.
    assignments = [[] for _ in range(args.shard_count)]
    loads = [0] * args.shard_count
    modules = sorted(by_module, key=lambda name: (-len(by_module[name]), name))
    for module in modules:
        target = min(range(args.shard_count), key=lambda index: (loads[index], index))
        assignments[target].append(module)
        loads[target] += len(by_module[module])

    selected_modules = set(assignments[args.shard_index])
    selected_cases = []
    for module in by_module:
        if module in selected_modules:
            selected_cases.extend(by_module[module])

    print(
        "PARALLEL TEST MATRIX: shard {}/{} | modules={} | tests={} | total_tests={}".format(
            args.shard_index + 1,
            args.shard_count,
            len(selected_modules),
            len(selected_cases),
            sum(loads),
        ),
        flush=True,
    )
    if not selected_cases:
        print("ERROR: this shard received no tests.")
        return 2

    failures = 0
    errors = 0
    total_run = 0
    for iteration in range(1, args.repeat_count + 1):
        print(
            "LOOP MATRIX: shard {}/{} | round {}/{}".format(
                args.shard_index + 1, args.shard_count, iteration, args.repeat_count
            ),
            flush=True,
        )
        result = unittest.TextTestRunner(verbosity=2).run(
            unittest.TestSuite(selected_cases)
        )
        total_run += result.testsRun
        failures += len(result.failures)
        errors += len(result.errors)
        print(
            "ROUND RESULT: round={} tests={} failures={} errors={} skipped={}".format(
                iteration, result.testsRun, len(result.failures),
                len(result.errors), len(result.skipped)
            ),
            flush=True,
        )
    print(
        "FINAL SHARD RESULT: rounds={} tests_executed={} failures={} errors={}".format(
            args.repeat_count, total_run, failures, errors
        ),
        flush=True,
    )
    return 0 if failures == 0 and errors == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
