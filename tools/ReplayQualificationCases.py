"""Convert exact case inputs with a frozen CLI and retain digest-bound outcomes."""

import argparse
import os
from pathlib import Path
import re
import subprocess
import sys

from BindHostedPackage import FRAMEWORKS, REPOSITORY, pin, publish_json, read, require
from CheckHostedPackage import checked, physical
from QualificationRuntime import bind_portable_environment, bind_runtime, check_runtime_files


def replay(runtime, manifest, output, portable_environment, dotnet, identity_sha256=None):
    runtime, identity_pin, identity = bind_runtime(runtime, identity_sha256)
    framework = identity["Framework"]
    require(framework in FRAMEWORKS, f"Unexpected frozen framework: {framework}")
    prefix = f"src/Lokad.OoxPdf.Cli/bin/Release/{framework}"
    require(identity["Assets"][f"{prefix}/Lokad.OoxPdf.dll"] == identity["LibrarySha256"],
            "Frozen library identities differ")
    files = [f"{prefix}/{binary}" for binary in ("Lokad.OoxPdf.Cli.dll", "Lokad.OoxPdf.Cli.deps.json",
                                                "Lokad.OoxPdf.Cli.runtimeconfig.json", "Lokad.OoxPdf.dll")]
    assets = {name: identity["Assets"][name] for name in files}
    check_runtime_files(runtime, assets)
    cli = (runtime / prefix / "Lokad.OoxPdf.Cli.dll").absolute()

    manifest_path = physical(manifest)
    manifest_pin = pin(manifest_path)
    jobs = read(manifest_path)
    require(isinstance(jobs, list) and jobs, "Expected a nonempty case array")
    cases = {}
    for job in jobs:
        name, args = job["Id"], job.get("Arguments", [])
        require(re.fullmatch(r"[a-z0-9][a-z0-9-]*", name) and name not in cases, f"Invalid or repeated case ID: {name}")
        require(isinstance(args, list) and all(isinstance(arg, str) for arg in args), f"Invalid arguments: {name}")
        asset = {"Path": job["Input"], "Sha256": job["InputSha256"]}
        cases[name] = (checked(asset), asset, args)

    host = "windows" if sys.platform == "win32" else "ubuntu"
    workdir, environment_pin, fonts = bind_portable_environment(portable_environment)

    parent = physical(output.parent)
    require(Path("artifacts") in (parent, *parent.parents), "Expected a fresh output in artifacts/")
    output = parent / output.name
    output.mkdir()
    scratch = (output / "tmp").absolute()
    scratch.mkdir()
    environment = dict(os.environ, TMP=str(scratch), TEMP=str(scratch), TMPDIR=str(scratch))
    checks = {}
    for name, (source, asset, args) in cases.items():
        pdf = output / f"{name}.pdf"
        diagnostics = pdf.with_suffix(".json")
        with pdf.with_suffix(".log").open("xb") as log:
            result = subprocess.run([dotnet, cli, "convert", source.absolute(), pdf.absolute(), "--strict",
                                     "--diagnostics", diagnostics.absolute(), *args], cwd=workdir, env=environment,
                                    stdout=log, stderr=subprocess.STDOUT, timeout=60)
        require(result.returncode in (0, 3) and pdf.is_file() and diagnostics.is_file(), f"Conversion failed: {name}")
        require(pin(source) == asset, f"Case input changed during conversion: {name}")
        checks[name] = dict(Source=asset, Pdf=pin(pdf), Diagnostics=pin(diagnostics), StrictExit=result.returncode)
    check_runtime_files(runtime, {**assets, "identity.json": identity_pin["Sha256"]})
    for asset in [manifest_pin, *fonts]:
        checked(asset)
    evidence = dict(Host=host, Runtime=identity_pin, Manifest=manifest_pin, Checks=checks)
    if environment_pin is not None:
        checked(environment_pin)
        evidence["PortableEnvironment"] = environment_pin
    publish_json(output / "evidence.json", evidence)
    if not any(scratch.iterdir()):
        scratch.rmdir()
    print(f"Converted {len(checks)} exact {host} cases with the frozen {framework} CLI.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("runtime", type=Path, help="Frozen artifact directory")
    parser.add_argument("manifest", type=Path, help="JSON array of case IDs, pinned inputs and arguments")
    parser.add_argument("output", type=Path, help="Fresh output directory under artifacts/")
    parser.add_argument("--runtime-identity-sha256", help="Expected identity.json SHA-256 (required outside the repository)")
    parser.add_argument("--portable-environment", type=Path, help="Existing binding with a working directory and font pins")
    parser.add_argument("--dotnet", default=str(Path.home() / ".dotnet" / ("dotnet.exe" if os.name == "nt" else "dotnet")))
    args = parser.parse_args()
    require(Path.cwd() == REPOSITORY, "Run from the repository root")
    replay(args.runtime, args.manifest, args.output, args.portable_environment, args.dotnet, args.runtime_identity_sha256)


if __name__ == "__main__":
    main()
