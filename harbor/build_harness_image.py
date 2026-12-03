"""Build an explicitly tagged local agent image from a SpreadsheetBench base image."""

import argparse
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from urllib.parse import urlsplit


HERE = Path(__file__).resolve().parent
BASES = ("spreadsheetbench-v2:pinned", "spreadsheetbench-v2-gsheets:pinned")
HARNESSES = ("mini-swe-agent", "swe-agent", "claude-code", "codex")
VERSION = r"[0-9][A-Za-z0-9.+-]*"


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--image", required=True, help="Output image with an explicit tag")
    parser.add_argument("--base", choices=BASES, default=BASES[0])
    parser.add_argument("--harness", action="append", required=True, metavar="NAME=VERSION",
                        help="Repeat for multiple harnesses: " + ", ".join(HARNESSES))
    parser.add_argument("--package", action="append", default=[], metavar="NAME[==VERSION]",
                        help="Add a Python package to system Python and each Python harness")
    parser.add_argument("--index-url", default="https://pypi.org/simple",
                        help="Public Python package index for this build")
    parser.add_argument("--build-network", choices=("default", "host"), default="default",
                        help="Use host with a host-local HTTP proxy during the build")
    args = parser.parse_args()
    tag = args.image.rsplit("/", 1)[-1]
    if ":" not in tag or not tag.split(":", 1)[1] or args.image.startswith("-") or "@" in args.image:
        parser.error("--image needs a repository and tag, e.g. ssb-mini:2.4.6")
    normalized = args.image.removeprefix("index.docker.io/").removeprefix("docker.io/").removeprefix("library/")
    if normalized in BASES:
        parser.error("use a different name from the base images")
    index = urlsplit(args.index_url)
    if (index.scheme not in {"http", "https"} or not index.hostname or
            index.username is not None or index.password is not None or index.query or index.fragment):
        parser.error("--index-url must be an HTTP(S) package index without credentials, query or fragment")
    versions = {}
    for spec in args.harness:
        name, _, version = spec.partition("=")
        if name not in HARNESSES or not re.fullmatch(VERSION, version) or name in versions:
            parser.error(f"invalid or duplicate harness {spec!r}; use NAME=VERSION")
        versions[name] = version
    for package in args.package:
        if not re.fullmatch(rf"[a-zA-Z0-9][a-zA-Z0-9_.-]*(=={VERSION})?", package):
            parser.error(f"invalid package {package!r}; use NAME or NAME==VERSION")
    return args, versions


def stage_swe_fork(context, version):
    """Include the fork's package, tools and configuration. Task and run directories stay on the host."""
    fork = HERE.parent / "SWE-agent"
    declared = re.search(r'^__version__ = "([^"]+)"', (fork / "sweagent/__init__.py").read_text(), re.M)
    if not declared or declared[1] != version:
        raise SystemExit(f"swe-agent={version} differs from the version declared in SWE-agent/sweagent/__init__.py")
    target = context / "swe-fork"
    target.mkdir()
    for name in ("pyproject.toml", "uv.lock", ".python-version", "README.md", "LICENSE"):
        shutil.copyfile(fork / name, target / name)
    # Select source by type and location so release archives also build without .git.
    # Only runtime files are staged, not local logins, generated trajectories or workbooks.
    patterns = ("sweagent/**/*.py", "config/spreadsheet.yaml", "config/visualisation.yaml",
                "tools/*/bin/*", "tools/*/config.yaml", "tools/*/install.sh", "tools/*/lib/**/*.py")
    for pattern in patterns:
        for source in fork.glob(pattern):
            if source.name.startswith(".") or not source.is_file():
                continue
            if source.is_symlink() or not source.resolve().is_relative_to(fork.resolve()):
                raise ValueError(f"unexpected symlink in fork sources: {source}")
            if source.parent.name == "bin" and source.suffix not in {"", ".sh", ".py"}:
                continue
            dest = target / source.relative_to(fork)
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(source.read_bytes().replace(b"\r\n", b"\n"))
            shutil.copymode(source, dest)
    shell = HERE / "install_swe_fork.sh"
    (context / shell.name).write_bytes(shell.read_bytes().replace(b"\r\n", b"\n"))


def build(args, versions, context):
    if subprocess.run(["docker", "image", "inspect", args.base],
                      stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL).returncode:
        raise SystemExit(f"Base image {args.base} is unavailable. Build it first with harbor/build_local_images.sh.")
    # This context is created from scratch; Docker never receives the project, .env or benchmark data.
    script = HERE / "install_harness.sh"
    (context / script.name).write_bytes(script.read_bytes().replace(b"\r\n", b"\n"))
    layers = [f"FROM {args.base}", "ARG SSB_INDEX_URL", "COPY install_harness.sh /opt/ssb-build/install_harness.sh"]
    if "swe-agent" in versions:
        stage_swe_fork(context, versions["swe-agent"])
        layers.extend(["COPY swe-fork/ /opt/sweagent-repo/",
                       "COPY install_swe_fork.sh /opt/ssb-build/install_swe_fork.sh"])
    for name, version in versions.items():
        command = ["bash", "/opt/ssb-build/install_harness.sh", name, version, *args.package]
        layers.append("RUN " + json.dumps(command))
    if args.package:
        command = ["bash", "/opt/ssb-build/install_harness.sh", "packages", *args.package]
        layers.append("RUN " + json.dumps(command))
    (context / "Dockerfile").write_text("\n".join(layers) + "\n", encoding="utf-8")
    cmd = ["docker", "build", "--pull=false", "--network", args.build_network,
           "--build-arg", f"SSB_INDEX_URL={args.index_url}",
           "--label", "org.spreadsheetbench.harnesses=" + json.dumps(versions, separators=(",", ":")),
           "--label", "org.spreadsheetbench.base=" + args.base, "-t", args.image]
    if args.build_network == "host":
        # Predefined Docker proxy args are not saved in history or final image ENV.
        for name in ("HTTP_PROXY", "HTTPS_PROXY", "NO_PROXY", "ALL_PROXY",
                     "http_proxy", "https_proxy", "no_proxy", "all_proxy"):
            if name in os.environ:
                cmd.extend(["--build-arg", name])
    subprocess.run([*cmd, str(context)], check=True)


if __name__ == "__main__":
    args, versions = parse_args()
    with tempfile.TemporaryDirectory(prefix="ssb-image-") as staging:
        build(args, versions, Path(staging))
