"""E2B environment for the SpreadsheetBench 2 tasks: one shared template instead of a registry.

Harbor's E2B environment can start from ``docker_image`` only when E2B can pull it, and
``spreadsheetbench-v2:pinned`` is local. This subclass builds the same Dockerfile
(SWE-agent/spreadsheet.Dockerfile, context = the repo root) as an E2B template, named by a hash
of the Dockerfile and the files it copies. Every task's agent sandbox and its separate verifier
sandbox start from it; Harbor uploads the task's environment/ (the input) into the agent's workdir and
tests/ into the verifier only. The image holds no grader: each task ships evaluation/ in tests/eval/,
so only the verifier ever has it.

Use with ``environment.import_path: ssb_e2b:SSBE2BEnvironment`` and ``PYTHONPATH=harbor``.
Pre-build with ``python harbor/ssb_e2b.py``.

The exec/download hardening, where each piece was found in QA runs:
HTTP/1.1 (HTTP/2 flood protection dropped streams with many sandboxes), reattaching exec by pid
with an exit-status marker (a dropped stream never runs a command twice), artifact download
retries, and one build per template across processes (E2B cancels a build resubmitted by name).
"""

from __future__ import annotations

import asyncio
import fcntl
import hashlib
import json
import os
import sys
import time
import uuid
from pathlib import Path
from typing import override

os.environ.setdefault("E2B_HTTP_VERSION", "1.1")

from e2b import AsyncTemplate, Template
from e2b.exceptions import NotFoundException
from e2b.sandbox.commands.command_handle import CommandExitException

from harbor.environments.base import ExecResult
from harbor.environments.definition import effective_exec_cwd
from harbor.environments.e2b import E2BEnvironment

ROOT = Path(__file__).resolve().parent.parent
DOCKERFILE = ROOT / "SWE-agent" / "spreadsheet.Dockerfile"
# What the Dockerfile COPYs from the context: the template's content hash covers these.
COPIED = [ROOT / "SWE-agent" / "tools" / "view_xlsx" / "bin" / "view_xlsx",
          ROOT / "SWE-agent" / "tools" / "submit" / "bin" / "submit"]
LOCAL_IMAGE = "spreadsheetbench-v2:pinned"
CACHE = ROOT / ".cache"
BUILD_LOGS = CACHE / "e2b-logs"
REGISTRY = CACHE / "e2b-templates.json"
MAX_RECONNECTS = 10
CPUS, MEMORY_MB = 4, 8192  # E2B caps a sandbox at 8 GB; Debugging 10's verifier needs ~3 GB, the oracle ~2.2 GB

_lock = asyncio.Lock()
_built: set[str] = set()


def template_name(dockerfile: str | None = None, copied: list[Path] = COPIED, prefix: str = "ssb2",
                  skip: tuple[str, ...] = ()) -> str:
    """Name from a hash of the Dockerfile (its text; default DOCKERFILE's) and the files it copies, minus `skip`
    (paths relative to the repo root that .dockerignore keeps out of the image)."""
    digest = hashlib.sha256(dockerfile.encode() if dockerfile is not None else DOCKERFILE.read_bytes())
    for top in copied:
        for path in sorted([top] if top.is_file() else (p for p in top.rglob("*") if p.is_file())):
            rel = path.relative_to(ROOT).as_posix()
            if "__pycache__" in path.parts or any(rel == s or rel.startswith(s + "/") for s in skip):
                continue
            digest.update(rel.encode() + b"\0")
            digest.update(hashlib.sha256(path.read_bytes()).digest())
    return f"{prefix}-{digest.hexdigest()[:12]}"


def _registry() -> set[str]:
    try:
        return set(json.loads(REGISTRY.read_text()))
    except (FileNotFoundError, ValueError):
        return set()


def _register(name: str) -> None:
    with (CACHE / "e2b-templates.lock").open("w") as fh:
        fcntl.flock(fh, fcntl.LOCK_EX)
        REGISTRY.write_text(json.dumps(sorted(_registry() | {name}), indent=1))


async def ensure_template(log=print, name: str | None = None, dockerfile: str | None = None,
                          ignore: list[str] | None = None) -> str:
    """Build the image's Dockerfile (or `dockerfile`, its text, as template `name`) as an E2B template unless this
    machine already has. `ignore`: extra .dockerignore patterns for the build context."""
    name = name or template_name()
    async with _lock:
        if name in _built or name in _registry():
            _built.add(name)
            return name
        CACHE.mkdir(parents=True, exist_ok=True)
        with (CACHE / f"e2b-{name}.lock").open("w") as lock_fh:
            await asyncio.to_thread(fcntl.flock, lock_fh, fcntl.LOCK_EX)
            if name not in _registry():
                log(f"[ssb-e2b] building template {name} from "
                    f"{DOCKERFILE if dockerfile is None else 'the given Dockerfile text'}")
                builder = Template(file_context_path=str(ROOT), file_ignore_patterns=ignore).from_dockerfile(
                    str(DOCKERFILE) if dockerfile is None else dockerfile)
                BUILD_LOGS.mkdir(parents=True, exist_ok=True)
                with (BUILD_LOGS / f"{name}.log").open("w") as fh:
                    await AsyncTemplate.build(builder, name, cpu_count=CPUS, memory_mb=MEMORY_MB,
                                              on_build_logs=lambda e: print(e, file=fh, flush=True))
                _register(name)
        _built.add(name)
        return name


class SSBE2BEnvironment(E2BEnvironment):
    """E2B with the agent and verifier sandboxes started from the shared spreadsheetbench-v2 template."""

    @override
    async def _does_template_exist(self) -> bool:
        if self.task_env_config.docker_image != LOCAL_IMAGE:
            raise ValueError(f"SSBE2BEnvironment expects docker_image {LOCAL_IMAGE!r}, "
                             f"got {self.task_env_config.docker_image!r}")
        self._template_name = template_name()
        return self._template_name in _built

    @override
    async def _create_template(self):
        self._template_name = await ensure_template(log=self.logger.info)

    @override
    async def exec(
        self,
        command: str,
        cwd: str | None = None,
        env: dict[str, str] | None = None,
        timeout_sec: int | None = None,
        user: str | int | None = None,
    ) -> ExecResult:
        """Like E2BEnvironment.exec, but survives a dropped command stream: reattach to the process by pid,
        with its exit status also written to a marker file in case it ends while we are disconnected."""
        marker = f"/tmp/.ssb-exec-{uuid.uuid4().hex}"
        wrapped = f"(\n{command}\n)\nrc=$?; echo $rc > {marker}; exit $rc"
        user = self._resolve_user(user)
        started = time.monotonic()
        handle = await self._start(
            wrapped, marker,
            cwd=effective_exec_cwd(cwd, self.task_env_config.workdir, self._workdir),
            env=self._merge_env(env),
            timeout_sec=timeout_sec,
            user=str(user) if user is not None else "root",
        )
        if handle is None:
            return ExecResult(stdout="", stderr="", return_code=await self._exit_code(marker))
        out = err = ""
        for attempt in range(MAX_RECONNECTS + 1):
            try:
                result = await handle.wait()
                return ExecResult(stdout=out + (result.stdout or ""), stderr=err + (result.stderr or ""),
                                  return_code=result.exit_code)
            except CommandExitException as exc:
                return ExecResult(stdout=out + (exc.stdout or ""), stderr=err + (exc.stderr or ""),
                                  return_code=exc.exit_code)
            except Exception as exc:  # noqa: BLE001 - stream errors surface from several SDK layers
                out += handle.stdout or ""
                err += handle.stderr or ""
                if attempt == MAX_RECONNECTS or not await self._sandbox_alive():
                    raise
                self.logger.warning(f"exec stream dropped ({type(exc).__name__}: {str(exc)[:120]}); "
                                    f"reattaching to pid {handle.pid}")
                await asyncio.sleep(min(30, 2 ** attempt))
                code = await self._exit_code(marker)
                if code is not None:
                    return ExecResult(stdout=out, stderr=err, return_code=code)
                remaining = 0 if not timeout_sec else max(1, int(timeout_sec - (time.monotonic() - started)))
                try:
                    handle = await self._sandbox.commands.connect(handle.pid, timeout=remaining)
                except NotFoundException:
                    code = await self._exit_code(marker)
                    if code is not None:
                        return ExecResult(stdout=out, stderr=err, return_code=code)
                    raise exc from None
        raise RuntimeError("unreachable")

    async def _start(self, wrapped: str, marker: str, **kwargs):
        """Dispatch, retrying failures Harbor treats as final; the marker makes a retry safe."""
        for attempt in range(4):
            try:
                return await self._dispatch_command(wrapped, **kwargs)
            except Exception as exc:  # noqa: BLE001
                if attempt == 3 or not await self._sandbox_alive():
                    raise
                self.logger.warning(f"exec dispatch failed ({type(exc).__name__}: {str(exc)[:120]}); "
                                    "checking before retry")
                await asyncio.sleep(10 * (attempt + 1))
                for proc in await self._sandbox.commands.list():
                    if any(marker in arg for arg in (proc.args or [])):
                        return await self._sandbox.commands.connect(proc.pid, timeout=kwargs.get("timeout_sec") or 0)
                if await self._exit_code(marker) is not None:
                    return None
        raise RuntimeError("unreachable")

    async def _sandbox_alive(self) -> bool:
        for _ in range(3):
            try:
                return await self._sandbox.is_running()
            except Exception:  # noqa: BLE001
                await asyncio.sleep(5)
        return False

    async def _exit_code(self, marker: str) -> int | None:
        try:
            text = await self._sandbox.files.read(marker, user="root")
        except NotFoundException:
            return None
        return int(text.strip()) if text.strip().lstrip("-").isdigit() else None

    @override
    async def download_dir(self, source_dir: str, target_dir: Path | str):
        # A failed artifact transfer would be graded as "no output": retry before giving up.
        for attempt in range(1, 6):
            try:
                return await super().download_dir(source_dir, target_dir)
            except Exception as exc:  # noqa: BLE001
                if attempt == 5:
                    raise
                self.logger.warning(f"download_dir {source_dir} attempt {attempt} failed: {exc}; retrying")
                await asyncio.sleep(5 * attempt)


if __name__ == "__main__":
    print(asyncio.run(ensure_template()))
    sys.exit(0)
