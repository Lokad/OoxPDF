"""Bind physical frozen runtime files for local qualification commands."""

import json
from pathlib import Path
import re

from BindHostedPackage import REPOSITORY, pin, read, require
from CheckHostedPackage import checked, physical


def bind_runtime(directory, identity_sha256):
    absolute = REPOSITORY / directory
    if absolute.is_relative_to(REPOSITORY):
        directory = physical(absolute)
    else:
        require(directory.is_absolute() and identity_sha256 is not None,
                "An external runtime requires an absolute path and --runtime-identity-sha256")
        require(directory.resolve(strict=True) == directory, f"Expected a physical runtime directory: {directory}")
    require(directory.is_dir(), f"Expected a runtime directory: {directory}")
    if identity_sha256 is not None:
        require(re.fullmatch(r"[0-9a-fA-F]{64}", identity_sha256), "Expected a SHA-256 runtime identity digest")

    path = _runtime_file(directory, "identity.json")
    data = path.read_bytes()
    identity_pin = pin(path, data)
    require(identity_sha256 is None or identity_pin["Sha256"] == identity_sha256.upper(),
            f"Recorded runtime identity digest differs: {path}")
    return directory, identity_pin, json.loads(data)


def bind_portable_environment(path):
    if path is None:
        return REPOSITORY, None, []
    binding = pin(physical(path))
    portable = read(checked(binding))
    directory = REPOSITORY / physical(Path(portable["PortableWorkdir"]))
    fonts = portable["Fonts"]
    for font in fonts:
        checked(font)
    return directory, binding, fonts


def check_runtime_files(directory, hashes):
    for name, expected in hashes.items():
        path = _runtime_file(directory, name)
        require(pin(path)["Sha256"] == expected, f"Recorded digest differs: {path}")


def _runtime_file(directory, name):
    relative = Path(name)
    require(relative.parts and not relative.anchor and ".." not in relative.parts,
            f"Expected a relative runtime file: {name}")
    path = directory / relative
    absolute = REPOSITORY / path
    require(absolute.resolve(strict=True) == absolute and absolute.is_file(), f"Expected a physical runtime file: {path}")
    return path
