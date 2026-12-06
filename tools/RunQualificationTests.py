"""Run an exact test set on an existing frozen artifact without rebuilding."""

import argparse
import os
from pathlib import Path
from shutil import which
import subprocess
import sys

from BindHostedPackage import FRAMEWORKS, REPOSITORY, pin, publish_json, read, require
from CheckHostedPackage import checked, physical
from QualificationRuntime import bind_runtime, check_runtime_files


def run(runtime, test_set, output, portable_environment, dotnet, identity_sha256=None, skip_expectations=None):
    executable = which(dotnet)
    require(executable is not None, f"Cannot find .NET host: {dotnet}")
    executable = Path(executable).absolute()
    runtime, identity_pin, identity = bind_runtime(runtime, identity_sha256)
    framework = identity["Framework"]
    require(framework in FRAMEWORKS, f"Unexpected frozen framework: {framework}")
    test_directory = f"tests/Lokad.OoxPdf.Tests/bin/Release/{framework}"
    cli_directory = f"src/Lokad.OoxPdf.Cli/bin/Release/{framework}"
    runner = f"{test_directory}/Lokad.OoxPdf.Tests.dll"
    cli = f"{cli_directory}/Lokad.OoxPdf.Cli.dll"
    entries = identity["Assets"]
    require(runner in entries and cli in entries, "Frozen test runner or CLI missing from identity")
    require(all(entries.get(f"{directory}/Lokad.OoxPdf.dll") == identity["LibrarySha256"]
                for directory in (test_directory, cli_directory)), "Frozen library identities differ")
    check_runtime_files(runtime, entries)

    selection = pin(physical(test_set))
    methods = read(checked(selection))
    require(isinstance(methods, list) and methods and all(isinstance(method, str) and method.strip() for method in methods)
            and len(methods) == len(set(methods)), "Expected unique exact test names")
    skip_policy = None
    expected_skips = {}
    if skip_expectations is not None:
        skip_policy = pin(physical(skip_expectations))
        expected_skips = read(checked(skip_policy))
        require(isinstance(expected_skips, dict) and all(name in methods and isinstance(reason, str) and reason.strip()
                for name, reason in expected_skips.items()), "Expected skip reasons for selected exact test names")
    cwd = REPOSITORY
    environment_pin = None
    fonts = []
    if portable_environment is not None:
        environment_pin = pin(physical(portable_environment))
        portable = read(checked(environment_pin))
        cwd = REPOSITORY / physical(Path(portable["PortableWorkdir"]))
        fonts = portable["Fonts"]
        for font in fonts:
            checked(font)

    parent = physical(output.parent)
    require(parent.is_relative_to(Path("artifacts")), "Expected a fresh output in artifacts/")
    output = parent / output.name
    output.mkdir()
    scratch = (output / "tmp").absolute()
    scratch.mkdir()
    env = dict(os.environ, TMP=str(scratch), TEMP=str(scratch), TMPDIR=str(scratch),
               PATH=str(executable.parent) + os.pathsep + os.environ.get("PATH", ""),
               OOXPDF_TEST_CLI_ASSEMBLY=str((runtime / cli).absolute()), OOXPDF_TEST_REQUIRE_BOUND_TOOLS="1")
    report = output / "report.json"
    log = output / "runner.log"
    with log.open("xb") as stream:
        result = subprocess.run([executable, (runtime / runner).absolute(), "--test-set", checked(selection).absolute(), "--report", report.absolute()],
                                cwd=cwd, env=env, stdout=stream, stderr=subprocess.STDOUT)
    failure = f"Exact selection failed or skipped; see {log.as_posix()}"
    require(result.returncode == 0 and report.is_file(), failure)
    results = read(physical(report))
    tests = results["tests"]
    names = [entry["name"] for entry in tests]
    passed = sum(entry["outcome"] == "passed" for entry in tests)
    skipped = {entry["name"]: entry["detail"] for entry in tests if entry["outcome"] == "skipped"}
    require(sorted(names) == sorted(methods) and passed > 0 and passed + len(skipped) == len(methods) and
            (results["passed"], results["failed"], results["skipped"]) == (passed, 0, len(skipped)) and
            all(name in expected_skips and expected_skips[name] == reason for name, reason in skipped.items()), failure)
    check_runtime_files(runtime, {**entries, "identity.json": identity_pin["Sha256"]})
    for asset in [selection, *fonts]:
        checked(asset)
    host = "windows" if sys.platform == "win32" else "ubuntu"
    evidence = dict(Host=host, Runtime=identity_pin, TestSelection=selection, Report=pin(report), Log=pin(log))
    if environment_pin is not None:
        checked(environment_pin)
        evidence["PortableEnvironment"] = environment_pin
    if skip_policy is not None:
        checked(skip_policy)
        evidence["SkipExpectations"] = skip_policy
        evidence["ExpectedSkips"] = skipped
    publish_json(output / "evidence.json", evidence)
    if not any(scratch.iterdir()):
        scratch.rmdir()
    if skipped:
        print(f"{host}: {passed} passed and {len(skipped)} skipped as expected on the frozen {framework} runner.")
    else:
        print(f"{host}: all {passed} exact tests passed on the frozen {framework} runner.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("runtime", type=Path, help="Frozen artifact directory")
    parser.add_argument("test_set", type=Path, help="JSON array of exact test method names")
    parser.add_argument("output", type=Path, help="Fresh output directory under artifacts/")
    parser.add_argument("--runtime-identity-sha256", help="Expected identity.json SHA-256 (required outside the repository)")
    parser.add_argument("--portable-environment", type=Path, help="Existing binding with a working directory and font pins")
    parser.add_argument("--expected-skips", type=Path, help="JSON object mapping selected test names to exact skip reasons")
    parser.add_argument("--dotnet", default=str(Path.home() / ".dotnet" / ("dotnet.exe" if os.name == "nt" else "dotnet")))
    args = parser.parse_args()
    require(Path.cwd() == REPOSITORY, "Run from the repository root")
    run(args.runtime, args.test_set, args.output, args.portable_environment, args.dotnet, args.runtime_identity_sha256,
        args.expected_skips)
