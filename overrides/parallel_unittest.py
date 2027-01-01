"""Run unittest modules in balanced, isolated Windows CI shards.

Most modules remain atomic because some fixtures share module-level state. The
50.1K deterministic scenario module declares per-test weights and is split by
test method so a single long stress module cannot monopolize one runner.
"""
from __future__ import annotations

import argparse
import sys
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
    parser.add_argument("--expected-scenarios", type=int, default=50100)
    args = parser.parse_args()

    if args.shard_count < 1 or not 0 <= args.shard_index < args.shard_count:
        parser.error("invalid shard index/count")
    if args.repeat_count < 1 or args.repeat_count > 300:
        parser.error("repeat-count must be between 1 and 300")

    discovered = unittest.defaultTestLoader.discover(
        start_dir="tests", pattern="test*.py"
    )
    by_module = {}
    for case in iter_cases(discovered):
        module = case.__class__.__module__
        by_module.setdefault(module, []).append(case)

    def module_for(name):
        # unittest discovery can import tests as either `test_x` or
        # `tests.test_x` depending on the checkout/package layout.
        module_obj = sys.modules.get(name) or sys.modules.get(name.rsplit('.', 1)[-1])
        if module_obj is not None:
            return module_obj
        # Last-resort identity lookup avoids silently dropping a stress manifest
        # when a loader uses a non-canonical module key.
        for candidate in tuple(sys.modules.values()):
            if candidate is not None and any(
                getattr(candidate, cls.__name__, None) is cls
                for cls in {case.__class__ for case in by_module.get(name, [])}
            ):
                return candidate
        return None

    if not by_module:
        print("ERROR: unittest discovery found no tests.")
        return 2

    assignments = [[] for _ in range(args.shard_count)]
    loads = [0] * args.shard_count
    gui_modules = {
        name for name in by_module
        if name.rsplit(".", 1)[-1] in {
            "test_formatting_toolbar_ui",
            "test_grid_selection_ui",
            "test_workspace_ui",
        }
    }

    def module_manifests(name: str):
        """Resolve manifests from the imported module, then its test classes."""
        cases = by_module[name]
        module_obj = module_for(name)
        case_weights = getattr(module_obj, "CASE_CLASS_COSTS", None) if module_obj else None
        scenario_weights = getattr(module_obj, "SCENARIO_COSTS", None) if module_obj else None
        if not isinstance(case_weights, dict):
            for case in cases:
                candidate = getattr(case.__class__, "CASE_CLASS_COSTS", None)
                if isinstance(candidate, dict):
                    case_weights = candidate
                    break
        if not isinstance(scenario_weights, dict):
            for case in cases:
                candidate = getattr(case.__class__, "SCENARIO_COSTS", None)
                if isinstance(candidate, dict):
                    scenario_weights = candidate
                    break
        return module_obj, case_weights, scenario_weights

    def estimated_module_cost(name: str) -> int:
        module_obj, case_weights, scenario_weights = module_manifests(name)
        cost = len(by_module[name])
        if isinstance(case_weights, dict):
            cost += sum(int(case_weights.get(case.__class__.__name__, 1)) for case in by_module[name])
        elif module_obj is not None:
            for key, value in vars(module_obj).items():
                if key.endswith("_CASES") and isinstance(value, int):
                    cost += value
        if any("scenarios" in case.__class__.__dict__ for case in by_module[name]):
            cost += sum(scenario_weights.values()) if isinstance(scenario_weights, dict) else args.expected_scenarios
        return max(cost, 1)

    module_costs = {name: estimated_module_cost(name) for name in by_module}
    for name in sorted(gui_modules):
        assignments[0].extend(by_module[name])
        loads[0] += module_costs[name]

    available_shards = list(range(1, args.shard_count)) or [0]
    modules = sorted(
        (name for name in by_module if name not in gui_modules),
        key=lambda name: (-module_costs[name], name),
    )
    expected_total = 0
    for module in modules:
        module_obj, case_weights, weights = module_manifests(module)
        if isinstance(weights, dict):
            module_total = sum(weights.values())
            expected_total += module_total
            if module_total != args.expected_scenarios:
                print(
                    "ERROR: weighted scenario manifest totals {} but expected {}."
                    .format(module_total, args.expected_scenarios),
                    flush=True,
                )
                return 2
            for case in by_module[module]:
                cost = int(weights.get(case._testMethodName, 1))
                target = min(available_shards, key=lambda index: (loads[index], index))
                assignments[target].append(case)
                loads[target] += cost
        else:
            if isinstance(case_weights, dict):
                for case in by_module[module]:
                    cost = int(case_weights.get(case.__class__.__name__, 1))
                    target = min(available_shards, key=lambda index: (loads[index], index))
                    assignments[target].append(case)
                    loads[target] += cost
            else:
                target = min(available_shards, key=lambda index: (loads[index], index))
                assignments[target].extend(by_module[module])
                loads[target] += module_costs[module]

    if expected_total != args.expected_scenarios:
        print(
            "ERROR: discovered stress scenarios total {} but expected {}."
            .format(expected_total, args.expected_scenarios),
            flush=True,
        )
        return 2

    print("ESTIMATED SHARD LOADS: {}".format(
        {index: loads[index] for index in range(args.shard_count)}
    ), flush=True)

    selected_cases = assignments[args.shard_index]
    selected_modules = {case.__class__.__module__ for case in selected_cases}
    selected_stress_cases = [
        case for case in selected_cases
        if "scenarios" in case.__class__.__dict__
    ]
    expected_shard_scenarios = 0
    for case in selected_stress_cases:
        manifest = getattr(module_for(case.__class__.__module__), "SCENARIO_COSTS", None)
        if not isinstance(manifest, dict):
            manifest = getattr(case.__class__, "SCENARIO_COSTS", {})
        expected_shard_scenarios += int(manifest.get(case._testMethodName, 0))

    print(
        "PARALLEL TEST MATRIX: shard {}/{} | modules={} | tests={} | estimated_work={} | expected_scenarios={}".format(
            args.shard_index + 1,
            args.shard_count,
            len(selected_modules),
            len(selected_cases),
            loads[args.shard_index],
            expected_shard_scenarios,
        ),
        flush=True,
    )
    if not selected_cases:
        print("ERROR: this shard received no tests.")
        return 2

    failures = 0
    errors = 0
    total_run = 0
    total_scenarios = 0
    total_skipped = 0
    total_deferred_skips = 0
    stress_classes = {case.__class__ for case in selected_stress_cases}
    for iteration in range(1, args.repeat_count + 1):
        print(
            "LOOP MATRIX: shard {}/{} | round {}/{}".format(
                args.shard_index + 1, args.shard_count, iteration, args.repeat_count
            ),
            flush=True,
        )
        for case in selected_cases:
            cls = case.__class__
            if "scenarios" in cls.__dict__:
                cls.scenarios = 0
        result = unittest.TextTestRunner(verbosity=2).run(
            unittest.TestSuite(selected_cases)
        )
        total_run += result.testsRun
        round_scenarios = sum(int(getattr(cls, "scenarios", 0)) for cls in stress_classes)
        total_scenarios += round_scenarios
        round_failures = len(result.failures)
        round_errors = len(result.errors)
        round_skipped = len(result.skipped)
        total_skipped += round_skipped
        deferred_skips = [
            (case, reason) for case, reason in result.skipped
            if case.__class__.__module__.rsplit(".", 1)[-1] == "test_calc_integration"
            and reason == "LibreOffice is not installed"
        ]
        unexpected_skips = [
            (case, reason) for case, reason in result.skipped
            if (case, reason) not in deferred_skips
        ]
        total_deferred_skips += len(deferred_skips)
        if unexpected_skips:
            round_errors += len(unexpected_skips)
            for case, reason in unexpected_skips:
                print("UNEXPECTED SKIP (not counted as pass): {} — {}".format(case.id(), reason), flush=True)
        if deferred_skips:
            print("DEFERRED ENVIRONMENT SKIPS: {} Calc cases require the mandatory package-stage LibreOffice run.".format(len(deferred_skips)), flush=True)
        if stress_classes and round_scenarios != expected_shard_scenarios:
            round_errors += 1
            print("SCENARIO COUNT ERROR: expected={} actual={}".format(
                expected_shard_scenarios, round_scenarios), flush=True)
        failures += round_failures
        errors += round_errors
        print(
            "ROUND RESULT: round={} tests={} scenarios={} expected_scenarios={} failures={} errors={} skipped={}".format(
                iteration, result.testsRun, round_scenarios, expected_shard_scenarios,
                round_failures, round_errors, round_skipped
            ),
            flush=True,
        )
        if round_failures or round_errors:
            print("STOP MATRIX: first failing round {}; later rounds were not run.".format(
                iteration), flush=True)
            break
    print(
        "FINAL SHARD RESULT: requested_rounds={} completed_rounds={} tests_executed={} scenarios_executed={} failures={} errors={} skipped_not_passed={} deferred_to_package={}".format(
            args.repeat_count, min(args.repeat_count, iteration), total_run, total_scenarios, failures, errors, total_skipped, total_deferred_skips
        ),
        flush=True,
    )
    return 0 if failures == 0 and errors == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
