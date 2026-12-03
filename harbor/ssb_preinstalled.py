"""Use harnesses baked into a named local image and keep Harbor's normal remote setup."""

from __future__ import annotations

from typing import override

from harbor.agents.installed.base import BaseInstalledAgent
from harbor.agents.installed.codex import Codex
from harbor.environments.base import BaseEnvironment


class ImageInstalledAgent(BaseInstalledAgent):
    """Check the executable before handing the task and model credentials to the harness."""

    remote_default_version: str | None = None

    def image_version_command(self) -> str | None:
        return self.get_version_command()

    @override
    async def install(self, environment: BaseEnvironment) -> None:
        harnesses = getattr(environment, "preinstalled_harnesses", None)
        if harnesses is None:
            if self._version is None:
                self._version = self.remote_default_version
            await self.install_on_other_backends(environment)
            return

        name = self.name()
        image = environment.selected_image
        installed = harnesses.get(name)
        if not installed:
            raise RuntimeError(f"Image {image!r} does not contain harness {name!r}. Select an image built with it.")
        if self._version is not None and installed != self._version:
            raise RuntimeError(f"Image {image!r} contains {name} {installed}, but this run requests {self._version}.")

        command = self.image_version_command()
        if not command:
            raise RuntimeError(f"Cannot verify the installed {name} executable in {image!r}.")
        result = await environment.exec(command=command)
        if result.return_code != 0:
            raise RuntimeError(f"The {name} version check failed in image {image!r} (exit {result.return_code}).")
        actual = self.parse_version(result.stdout or "")
        if actual != installed:
            raise RuntimeError(f"Image {image!r} declares {name} {installed}, but its executable reports {actual!r}.")
        self._version = actual
        self.logger.info("Using preinstalled %s %s from %s", name, actual, image)

    async def install_on_other_backends(self, environment: BaseEnvironment) -> None:
        await super().install(environment)


class PreinstalledCodex(ImageInstalledAgent, Codex):
    """Harbor's Codex CLI with a version check for local SpreadsheetBench images."""
