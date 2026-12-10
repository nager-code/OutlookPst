"""Summarizes a Cobertura coverage file as a Markdown table and checks it against floors.

Usage: coverage.py <coverage.cobertura.xml> [Package=line-rate ...]

Prints the line and branch coverage of every package (assembly). A package given with a floor fails the run when
its line coverage is below it, so that coverage only goes down on purpose: lower the floor in the workflow then.
"""
import sys
import xml.etree.ElementTree as ET


def main(argv):
    if len(argv) < 2:
        print(__doc__)
        return 2
    floors = {}
    for arg in argv[2:]:
        name, _, rate = arg.partition("=")
        floors[name] = float(rate)

    packages = {p.get("name"): p for p in ET.parse(argv[1]).getroot().iter("package")}
    print("| Assembly | Lines | Branches | Floor (lines) |")
    print("|---|---:|---:|---:|")
    failed = []
    for name in sorted(packages):
        p = packages[name]
        line, branch = float(p.get("line-rate")), float(p.get("branch-rate"))
        floor = floors.get(name)
        print(f"| {name} | {line:.1%} | {branch:.1%} | {'' if floor is None else f'{floor:.0%}'} |")
        if floor is not None and line < floor:
            failed.append(f"{name}: {line:.1%} of the lines, below {floor:.0%}")
    missing = [name for name in floors if name not in packages]
    for name in missing:
        failed.append(f"{name}: not measured")
    for message in failed:
        print(f"::error::Coverage {message}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
