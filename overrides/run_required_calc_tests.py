"""Run Calc interoperability tests as mandatory, non-skippable release gates."""
import sys
import unittest


def main() -> int:
    suite = unittest.defaultTestLoader.loadTestsFromName("tests.test_calc_integration")
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    skipped = len(result.skipped)
    print(
        "REQUIRED CALC TEST RESULT: tests_run={} skipped={} failures={} errors={}".format(
            result.testsRun, skipped, len(result.failures), len(result.errors)
        ),
        flush=True,
    )
    if result.testsRun < 2:
        print("ERROR: fewer than two Calc interoperability tests actually ran.", flush=True)
        return 1
    if skipped:
        for case, reason in result.skipped:
            print("ERROR: required Calc test was skipped: {} — {}".format(case.id(), reason), flush=True)
        return 1
    return 0 if not result.failures and not result.errors else 1


if __name__ == "__main__":
    raise SystemExit(main())
