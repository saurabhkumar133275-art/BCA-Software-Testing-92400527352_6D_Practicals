"""Generate and verify an all-pairs test suite for the Practical 7 form."""

import itertools
import json
from pathlib import Path

from allpairspy import AllPairs


PARAMETERS = {
    "Browser": ["Chrome", "Firefox"],
    "Operating System": ["Windows", "Linux"],
    "User Type": ["Admin", "Guest"],
    "Login Status": ["Valid", "Invalid"],
}
OUTPUT_FILE = Path(__file__).with_name("pairwise_cases.json")


def find_missing_pairs(test_cases):
    """Return all required two-factor value pairs that are not in the suite."""
    missing = []
    parameter_names = list(PARAMETERS)

    for first, second in itertools.combinations(parameter_names, 2):
        required = set(itertools.product(PARAMETERS[first], PARAMETERS[second]))
        covered = {
            (case[first], case[second])
            for case in test_cases
        }
        for first_value, second_value in sorted(required - covered):
            missing.append(
                f"{first}={first_value}, {second}={second_value}"
            )

    return missing


def main():
    parameter_values = list(PARAMETERS.values())
    generated_rows = list(AllPairs(parameter_values))
    test_cases = [
        dict(zip(PARAMETERS.keys(), row))
        for row in generated_rows
    ]
    missing_pairs = find_missing_pairs(test_cases)

    print(f"Generated test cases: {len(test_cases)}")
    if missing_pairs:
        print("ERROR: Pairwise coverage is incomplete.")
        for pair in missing_pairs:
            print(f"  Missing: {pair}")
        raise SystemExit(1)

    OUTPUT_FILE.write_text(
        json.dumps(test_cases, indent=2),
        encoding="utf-8",
    )
    print("Pairwise coverage: 100% (all value pairs are covered).")
    print(f"Test cases saved to: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
