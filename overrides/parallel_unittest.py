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
    if args.repeat_count < 1 or args.repeat_count > 200:
        parser.error("repeat-count must be between 1 and 200")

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

    # Keep Tk GUI modules together in shard 0: parallel Tk roots on one
    # Windows desktop session can interfere with each other. Balance all
    # non-GUI modules over the remaining isolated shards.
    assignments = [[] for _ in range(args.shard_count)]
    loads = [0] * args.shard_count
    gui_modules = {
        name for name in by_module
        if name.rsplit(".", 1)[-1] in {"test_formatting_toolbar_ui", "test_grid_selection_ui"}
    }
    for module in sorted(gui_modules):
        assignments[0].append(module)
        loads[0] += len(by_module[module])

    available_shards = list(range(1, args.shard_count)) or [0]
    modules = sorted(
        (name for name in by_module if name not in gui_modules),
        key=lambda name: (-len(by_module[name]), name),
    )
    for module in modules:
        target = min(available_shards, key=lambda index: (loads[index], index))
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
        # Stateful stress-test counters must be scoped to one round so
        # every round independently verifies exactly 10,000 assertions.
        for case in selected_cases:
            cls = case.__class__
            if "scenarios" in cls.__dict__:
                cls.scenarios = 0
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
