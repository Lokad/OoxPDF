"""Bind qualified local conversion receipts to the next hosted package stage."""

import argparse
from pathlib import Path
import re

from BindHostedPackage import git, pin, publish_json, read, require
from CheckHostedPackage import HOSTS, OUTCOME_ASSETS, REMOTE, checked, load_receipt, local_runtime, physical


def checkpoint(path):
    match = re.fullmatch(r"artifacts/release-gate(\d+)", path.as_posix())
    require(match, f"Expected a release stage directory: {path}")
    return int(match[1])


def prepare(stage, check_local, revision=None):
    stage_number = checkpoint(stage)
    stage = physical(stage)
    manifest = read(physical(stage / "transfer-inputs.json"))
    prior = Path(manifest["Predecessor"])
    prior_number = checkpoint(prior)
    require(prior_number < stage_number, "The predecessor must be an earlier stage")

    old = read(physical(prior / "bound-inputs.json"))
    portable = manifest.get("PortableEnvironment", old)
    if "PortableEnvironment" in manifest:
        font_directory = physical(Path(portable["PortableWorkdir"]) / "Fonts")
        require(portable["Fonts"] and all(checked(font).parent == font_directory for font in portable["Fonts"]),
                "Portable fonts must be pinned in the selected working directory")
    head = git("rev-parse", "HEAD").decode().strip()
    if revision is None:
        revision = head
    else:
        require(re.fullmatch(r"[0-9a-f]{40}", revision), "Expected a full Git revision")
        git("merge-base", "--is-ancestor", revision, head)
    proof = manifest["Qualification"]
    qualification = read(checked(proof))
    runtime = qualification["Runtime"]
    local_revision = qualification["Revision"]
    runtimes = local_runtime(dict(LocalIdentity=runtime, LocalRevision=local_revision))
    library_hash = runtimes["net11.0"][1]
    git("merge-base", "--is-ancestor", local_revision, revision)
    if check_local:
        git("merge-base", "--is-ancestor", old["Revision"], local_revision)
    else:
        remote = git("rev-parse", REMOTE).decode().strip()
        git("merge-base", "--is-ancestor", old["Revision"], remote)
        if remote == revision and local_revision != revision:
            # A pushed test-only repair can carry forward the qualified production bytes.
            git("merge-base", "--is-ancestor", old["Revision"], local_revision)
            changes = git("diff", "--name-only", "--no-renames", "-z", local_revision, revision).split(b"\0")[:-1]
            require(changes and all(re.fullmatch(rb"tests/Lokad\.OoxPdf\.Tests/[^/]+\.cs", name) for name in changes),
                    "Only test-source repairs may reuse an earlier runtime after the hosted revision is pushed")
        else:
            git("merge-base", "--is-ancestor", remote, local_revision)
    portfolio = qualification["Portfolio"]
    require(read(checked(old["LocalQualification"]))["Portfolio"] == portfolio, "Portfolio differs from the predecessor")
    related = {**manifest.get("RelatedQualifications", {}), "LocalQualification": proof}
    for asset in related.values():
        checked(asset)

    report_sets = {}
    for name, assets in manifest["Reports"].items():
        require(set(assets) == set(HOSTS), f"Both platform reports are required for {name}")
        reports = {host: read(checked(asset)) for host, asset in assets.items()}
        require(all(report["Runtime"] == runtime and report.get("Host", host) == host
                    for host, report in reports.items()), f"Runtime or platform differs for {name}")
        if (environment := reports["ubuntu"].get("PortableEnvironment")) is not None:
            replay = read(checked(environment))
            require(replay["PortableWorkdir"] == portable["PortableWorkdir"] and replay["Fonts"] == portable["Fonts"],
                    f"Ubuntu replay font binding differs from the planned transfer for {name}")
        report_sets[name] = reports

    controls = {}
    for name, selection in manifest["Controls"].items():
        require(re.fullmatch(r"[a-z0-9][a-z0-9-]*", name), f"Invalid control name: {name}")
        options = selection["Options"]
        require(isinstance(options, list) and all(isinstance(value, str) for value in options),
                f"Options must be an argument list for {name}")
        rows = {}
        for host, report in report_sets[selection["Reports"]].items():
            row = report["Checks"][selection["Check"]]
            require(row["StrictExit"] in (0, 3), f"The local conversion did not produce qualified output: {host}/{name}")
            for key in OUTCOME_ASSETS:
                checked(row[key])
            rows[host] = {key: row[key] for key in (*OUTCOME_ASSETS, "StrictExit")}
        windows, ubuntu = rows["windows"], rows["ubuntu"]
        require(windows["Source"] == ubuntu["Source"], f"Source differs between hosts for {name}")
        controls[name] = dict(Source=windows["Source"], Options=options, ExpectedWindows=windows, ExpectedUbuntu=ubuntu)
    require(controls, "Expected at least one transfer control")
    if check_local:
        print(f"Verified {len(controls)} local transfer controls on both hosts.")
        return

    predecessor = pin(physical(prior / "post-promotion.json"))
    staged = read(checked(predecessor))
    require((staged["Stage"], staged["Revision"]) == (prior_number, old["Revision"])
            and read(checked(staged["Qualification"]))["portfolio"] == portfolio,
            "The staged predecessor or its portfolio differs")
    checked(staged["Package"])
    summary = stage / "local-qualification.json"
    publish_json(summary, dict(Revision=local_revision, Runtime=runtime, Portfolio=portfolio, Qualifications=related,
        ReusedPortfolioOutcomes=qualification["ReusedPortfolioOutcomes"],
        InheritedDocxImageFailures=qualification["InheritedDocxImageFailures"]))
    binding = dict(Revision=revision, LocalRevision=local_revision, LocalIdentity=runtime, LocalQualification=pin(summary),
        PriorPackage=predecessor, RelatedQualifications=related, TransferScriptSource=old["TransferScriptSource"],
        Fonts=portable["Fonts"], PortableWorkdir=portable["PortableWorkdir"], Controls=controls)
    path = stage / "bound-inputs.json"
    publish_json(path, binding)
    for host, key in (("windows", "ExpectedWindows"), ("ubuntu", "ExpectedUbuntu")):
        checks = {f"{name}-net11.0": dict(**control[key], Runtime=runtime, LibrarySha256=library_hash)
                  for name, control in controls.items()}
        receipt = stage / f"local-{host}/evidence.json"
        publish_json(receipt, dict(Revision=revision, RuntimeRevision=local_revision, Phase="local",
            Platform=host, Binding=pin(path), Checks=checks))
        load_receipt(stage, binding, receipt, host, "local", runtimes)
    print(f"Bound {len(controls)} transfer controls on both hosts to the staged predecessor.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("stage", type=Path)
    parser.add_argument("--revision", help="Exact source commit to bind, defaulting to HEAD")
    parser.add_argument("--check-local", action="store_true", help="Verify the local witnesses without writing receipts")
    args = parser.parse_args()
    prepare(args.stage, args.check_local, args.revision)
