"""Stage an already qualified hosted package, or check its staging inputs read-only."""

import argparse
from datetime import datetime, timezone
import json
import os
from pathlib import Path
import re
import stat
from uuid import uuid4
from xml.etree import ElementTree
from zipfile import ZipFile

from BindHostedPackage import CONSUMER_CHECKS, FRAMEWORKS, REPOSITORY, digest, git, pin, read, require
from CheckHostedPackage import HOSTS, NUGET, REMOTE, checked, hosted_runtimes, load_receipt, local_runtime, physical


def json_bytes(value):
    return (json.dumps(value, indent=2) + "\n").encode("utf-8")


def safe_leaf(path):
    require((REPOSITORY / path).resolve() == REPOSITORY / path, f"Aliased output: {path}")
    if path.exists():
        info = path.lstat()
        require(stat.S_ISREG(info.st_mode) and info.st_nlink == 1 and
                not getattr(info, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_REPARSE_POINT,
                f"Expected an unshared regular file: {path}")


def write_once(path, data):
    safe_leaf(path)
    if path.exists():
        require(path.read_bytes() == data, f"Conflicting output: {path}")
        return
    with path.open("xb") as output:
        output.write(data)
        output.flush()
        os.fsync(output.fileno())


def verify_history(prior_pin, prior, previous, prior_promotion, seed_path):
    published = prior_promotion["published"]
    seed_pin = previous.get("rollbackInventory")
    bootstrap = seed_pin is None
    if seed_pin is None:
        require(seed_path is not None, "Supply the verified rollback inventory for this predecessor")
        seed_pin = pin(physical(seed_path))
    elif seed_path is not None:
        require(checked(seed_pin) == physical(seed_path), "The supplied inventory differs from the predecessor's")
    seed = read(checked(seed_pin))
    history = {}

    def keep(asset):
        path = Path(asset["Path"])
        require(path.parent == NUGET, f"Expected a flat rollback path: {path}")
        require(history.setdefault(path.name, asset) == asset, f"Conflicting rollback pin: {path}")

    for asset in seed["Files"]:
        keep(asset)
    cursor, receipt = prior_pin, prior
    while cursor != seed["PriorPackage"]:
        promotion = read(checked(receipt["Promotion"]))
        require(promotion["checkpoint"] == receipt["Stage"], "Rollback stage mismatch")
        for asset in promotion["rollback"].values():
            keep(asset)
        ancestor = read(checked(receipt["Qualification"]))["priorStage"]
        old = read(checked(ancestor))
        require(old["Stage"] < receipt["Stage"], "Rollback predecessors must move backward")
        cursor, receipt = ancestor, old

    require(len(history) == prior["RetainedRollbackFiles"] + len(published), "Rollback inventory differs")
    for name, sha in published.items():
        require(history.get(name) == {"Path": (NUGET / name).as_posix(), "Sha256": sha},
                f"Published asset differs: {name}")
    if bootstrap:
        for asset in history.values():
            checked(asset)
    else:
        # Older payloads can be archived once their exact bytes are recoverable.
        # Continue verifying their receipt chain and the live rollback bytes.
        for asset in prior_promotion["rollback"].values():
            require(history.get(Path(asset["Path"]).name) == asset, "Immediate rollback pin differs")
            checked(asset)
        for name in published:
            checked(history[name])
    return seed_pin, history


def verify_archive(package, revision, version):
    with ZipFile(package) as archive:
        metadata = ElementTree.fromstring(archive.read("Lokad.OoxPdf.nuspec")).find("{*}metadata")
        require(metadata.findtext("{*}id") == "Lokad.OoxPdf" and metadata.findtext("{*}version") == version and
                metadata.find("{*}repository").get("commit") == revision and not metadata.findall(".//{*}dependency"),
                "Package metadata differs")
        docs = [name for name in archive.namelist() if name.endswith(".md")]
        require({"README.md", "CHANGELOG.md", "docs/Capabilities.md", "docs/Migration.md", "docs/Hosting.md",
                 "docs/Usage.md"}.issubset(docs), "Missing packaged documentation")
        for name in docs:
            require(archive.read(name).replace(b"\r\n", b"\n") == git("show", f"{revision}:{name}").replace(b"\r\n", b"\n"),
                    f"Packaged documentation differs: {name}")
    return len(docs)


def replace_flat_assets(new, old, receipts, published):
    pending, replaced, created_receipts = {}, [], []
    try:
        for path, data in {**new, **receipts}.items():
            temporary = path.with_name(f".stage-{uuid4().hex}-{path.name}")
            write_once(temporary, data)
            pending[path] = temporary
        for path, expected in old.items():
            safe_leaf(path)
            require(path.read_bytes() == expected, f"Staged predecessor changed: {path}")
        for path in receipts:
            require(not path.exists(), f"Staging receipt already exists: {path}")
        for path, data in new.items():
            os.replace(pending[path], path)
            replaced.append(path)
            require(path.read_bytes() == data, f"Staged readback differs: {path}")
        for asset in published:
            checked(asset)
        for path in receipts:
            os.replace(pending[path], path)
            created_receipts.append(path)
    except BaseException:
        for path in reversed(replaced):
            recovery = path.with_name(f".restore-{uuid4().hex}-{path.name}")
            write_once(recovery, old[path])
            os.replace(recovery, path)
        for path in created_receipts:
            path.unlink()
        raise
    finally:
        for path in pending.values():
            path.unlink(missing_ok=True)


def stage_package(stage, seed_path, apply):
    match = re.fullmatch(r"release-gate(\d+)", stage.name)
    require(match and stage.parent == Path("artifacts"), "Expected artifacts/release-gate<number>")
    checkpoint = int(match[1])
    binding_path = physical(stage / "bound-inputs.json")
    binding = read(binding_path)
    revision = binding["Revision"]
    require(re.fullmatch(r"[a-f0-9]{40}", revision) and git("rev-parse", REMOTE).decode().strip() == revision,
            "Remote master revision differs")
    bound_path = physical(stage / "bound-hosted.json")
    bound = read(bound_path)
    hosted = hosted_runtimes(bound, revision)
    local = local_runtime(binding)
    for archive in bound["Archives"].values():
        checked(archive)

    prior_pin = binding["PriorPackage"]
    prior = read(checked(prior_pin))
    previous = read(checked(prior["Qualification"]))
    promotion = read(checked(prior["Promotion"]))
    require(prior["Stage"] == previous["checkpoint"] == promotion["checkpoint"] < checkpoint and
            prior["Revision"] == previous["revision"] == promotion["revision"], "Staged predecessor differs")
    git("merge-base", "--is-ancestor", prior["Revision"], revision)

    continuity_pin = binding["LocalQualification"]
    continuity = read(checked(continuity_pin))
    require(continuity["Revision"] == binding["LocalRevision"] and continuity["Runtime"] == binding["LocalIdentity"] and
            continuity["Portfolio"] == previous["portfolio"], "Local qualification or portfolio differs")
    portfolio = read(checked(previous["portfolio"]))
    require(len(portfolio["Outcomes"]) == continuity["ReusedPortfolioOutcomes"] and
            sum(bool(row["RetainedVisualFailures"]) for row in portfolio["Outcomes"]) == continuity["InheritedDocxImageFailures"],
            "Portfolio outcomes or retained failures differ")
    for threshold in portfolio["Thresholds"].values():
        checked(threshold)
    for row in portfolio["Outcomes"]:
        for key in ("Source", "OfficeReference", "CandidatePdf", "CandidateDiagnostics"):
            checked(row[key])
    checked(previous["pptxContinuity"])
    legend = read(checked(previous["legend"]))
    require(sorted(legend["Names"]) == [f"North West Region {index}" for index in range(1, 7)] and
            max(legend["MaxOriginX"], legend["MaxOriginY"], legend["MaxKey"]) <= legend["OriginThresholdPoints"] == 1,
            "Retained legend gate differs")
    for key in ("Source", "OfficePdf", "Pdf", "Diagnostics"):
        checked(legend[key])
    for asset in binding["RelatedQualifications"].values():
        checked(asset)
    for font in binding["Fonts"]:
        checked(font)
    require(checked(binding["TransferScriptSource"]) == Path("tools/CheckHostedPackage.py"), "Transfer tool differs")

    binary_path = physical(stage / "binary-continuity.json")
    binaries = read(binary_path)
    require(binaries["Revision"] == revision and checked(binaries["Hosted"]) == bound_path and
            binaries["MethodFingerprint"]["Methods"] > 0, "Binary continuity differs")
    checked(binaries["LocalLibrary"])
    require(binaries["LocalLibrary"]["Sha256"] == local["net11.0"][1], "Frozen library differs")
    for framework in FRAMEWORKS:
        for key in ("Library", "Pdb"):
            require(binaries["Bindings"][framework][key] == bound["Identities"][framework][key], "Framework binding differs")
            checked(bound["Identities"][framework][key])

    transfers, baselines = {}, {}
    local_count = hosted_count = 0
    for host in HOSTS:
        baseline = stage / f"local-{host}/evidence.json"
        transfer = stage / f"hosted-{host}/evidence.json"
        local_count += len(load_receipt(stage, binding, baseline, host, "local", local))
        hosted_count += len(load_receipt(stage, binding, transfer, host, "hosted", hosted))
        baselines[host], transfers[host] = pin(baseline), pin(transfer)
    require(local_count > 0 and hosted_count == local_count * len(FRAMEWORKS), "Missing transfer controls")

    package, symbols = checked(bound["Package"]), checked(bound["Symbols"])
    name = re.fullmatch(r"(Lokad\.OoxPdf\.(\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?))\.source-([a-f0-9]{9})\.nupkg", package.name)
    require(name and name[3] == revision[:9] and package.parent == NUGET and symbols == package.with_suffix(".snupkg"),
            "Invalid hosted archive names")
    prefix, version = name[1], name[2]
    require(set(bound["Consumers"]) == {f"{host}/{framework}" for host in ("Windows", "Ubuntu") for framework in FRAMEWORKS},
            "Incomplete package consumer coverage")
    for key, asset in bound["Consumers"].items():
        receipt = read(checked(asset))
        framework = key.split("/")[1]
        require(receipt["Framework"] == framework and all(receipt[check] is True for check in CONSUMER_CHECKS) and
                receipt["PackageSha256"] == receipt["RestoredPackageSha256"] == bound["Package"]["Sha256"] and
                receipt["LibrarySha256"] == hosted[framework][1] and receipt["PackageVersion"] == version,
                f"Package consumer differs: {key}")
    docs = verify_archive(package, revision, version)

    expected, published = promotion["updated"], promotion["published"]
    seed, history = verify_history(prior_pin, prior, previous, promotion, seed_path)
    baseline_path = stage / "local-transfer-preflight.json"
    baseline_data = json_bytes(dict(Revision=revision, LocalRevision=binding["LocalRevision"], LocalReports=baselines,
        VerifiedExactTransfers=local_count, NativeEvidence=continuity_pin, Binding=pin(binding_path)))
    qualification_path = stage / "qualification.json"
    qualification = dict(checkpoint=checkpoint, revision=revision, origin="Windows CI package", package=bound["Package"],
        symbols=bound["Symbols"], frameworks=bound["Identities"], sameArchiveConsumers=bound["Consumers"], sourceCI=bound["CI"],
        hostedBinding=pin(bound_path), binaries=pin(binary_path), transferTool=binding["TransferScriptSource"], integration=transfers,
        baselineInk=pin(baseline_path, baseline_data), portfolio=previous["portfolio"], portfolioContinuity=continuity_pin,
        changeQualifications={"LocalQualification": continuity_pin, **binding["RelatedQualifications"]},
        pptxContinuity=previous["pptxContinuity"], legend=previous["legend"], packedDocumentationFiles=docs,
        rollbackInventory=seed, priorStage=prior_pin, stagingTool=pin(Path(__file__).resolve().relative_to(REPOSITORY)),
        publication="Deferred")
    qualification_data = json_bytes(qualification)
    package_name, symbol_name = f"{prefix}.nupkg", f"{prefix}.snupkg"
    assets = {package_name: package.read_bytes(), symbol_name: symbols.read_bytes()}
    for archive, data in tuple(assets.items()):
        assets[f"{archive}.sha256"] = f"{digest(data)}  {archive}\n".encode("ascii")
    checksums = f"SHA256SUMS.{version}"
    assets[f"{checksums}.txt"] = assets[package_name + ".sha256"] + assets[symbol_name + ".sha256"]
    assets[f"{prefix}.qualification.json"] = qualification_data
    require(set(assets) == set(expected) and set(assets).isdisjoint(history), "Canonical assets differ")

    def versioned(name, suffix):
        base = checksums if name.startswith(checksums + ".") else prefix
        return NUGET / name.replace(base, f"{base}.source-{suffix}", 1)

    old = {}
    for name, sha in expected.items():
        path = checked({"Path": (NUGET / name).as_posix(), "Sha256": sha})
        safe_leaf(path)
        old[path] = path.read_bytes()
    backups = {name: pin(versioned(name, prior["Revision"][:9]), old[NUGET / name]) for name in expected}
    require(all(Path(item["Path"]).name not in history for item in backups.values()), "Rollback name already in inventory")
    planned = {name: digest(data) for name, data in assets.items()}
    manifest = dict(Revision=revision, PriorStage=prior_pin, Upcoming=planned, Rollback=backups,
                    RollbackInventory=seed, Publication="Deferred")
    if not apply:
        print(json_bytes(manifest).decode("utf-8"), end="")
        return

    write_once(baseline_path, baseline_data)
    write_once(qualification_path, qualification_data)
    write_once(stage / "promotion-preflight.json", json_bytes(manifest))
    for name, asset in backups.items():
        write_once(Path(asset["Path"]), old[NUGET / name])
    for name, data in assets.items():
        write_once(versioned(name, revision[:9]), data)

    now = datetime.now(timezone.utc).isoformat()
    promotion_path = stage / "promotion.json"
    promotion_data = json_bytes(dict(checkpoint=checkpoint, revision=revision, updated=planned, rollback=backups,
        published=published, sourceCI=bound["CI"], publication="Deferred", verifiedUtc=now))
    post = dict(Stage=checkpoint, Revision=revision, Package=pin(NUGET / package_name, assets[package_name]),
        Symbols=pin(NUGET / symbol_name, assets[symbol_name]), Qualification=pin(qualification_path, qualification_data),
        Promotion=pin(promotion_path, promotion_data), FlatFiles=len(assets),
        RetainedRollbackFiles=prior["RetainedRollbackFiles"] + len(backups), PreviousStageRollbackFiles=len(backups),
        PublishedFiles=len(published), SameArchiveConsumers=len(bound["Consumers"]), HostedTransferPairs=hosted_count,
        VerifiedPortfolioOutcomes=len(portfolio["Outcomes"]), Publication="Deferred", VerifiedUtc=now)
    replace_flat_assets({NUGET / name: data for name, data in assets.items()}, old,
                        {promotion_path: promotion_data, stage / "post-promotion.json": json_bytes(post)},
                        [history[name] for name in published])
    print(f"Stage {checkpoint} is staged. Package SHA-256 {post['Package']['Sha256']}.")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("stage", type=Path)
    parser.add_argument("--rollback-inventory", type=Path, help="Verified legacy inventory for the first shared promotion")
    parser.add_argument("--apply", action="store_true", help="Replace the canonical local release files")
    args = parser.parse_args()
    require(Path.cwd() == REPOSITORY, "Run from the repository root")
    stage = physical(args.stage)
    if args.apply:
        lock = physical(NUGET) / ".stage.lock"
        safe_leaf(lock)
        # Serialize local staging and recheck the predecessor after ownership is acquired.
        with lock.open("xb"):
            pass
        try:
            stage_package(stage, args.rollback_inventory, True)
        finally:
            lock.unlink()
    else:
        stage_package(stage, args.rollback_inventory, False)


if __name__ == "__main__":
    main()
