"""The chosen agent image and the verifier base must remain independent."""

import asyncio
import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock, patch

from harbor.models.task.config import EnvironmentConfig
from harbor.models.trial.paths import TrialPaths

import ssb_docker
from ssb_mini_swe_agent import SpreadsheetMiniSweAgent


BASE = "spreadsheetbench-v2:pinned"
MINI = "ssb-mini:2.4.6"


class TestLocalImages(unittest.TestCase):
    def test_selected_agent_image_and_separate_verifier(self):
        labels = {"org.spreadsheetbench.base": BASE, "org.spreadsheetbench.harnesses": '{"mini-swe-agent":"2.4.6"}'}

        def inspect(*args):
            return "mini-id " + json.dumps(labels) if args[-1] == MINI else "base-id null"

        with (tempfile.TemporaryDirectory() as tmp, patch.object(ssb_docker, "_docker", side_effect=inspect),
              patch.object(ssb_docker.SSBDockerEnvironment, "_egress_control_kernel_support", return_value=True)):
            config = EnvironmentConfig(docker_image=BASE)
            cases = [("trial__env", MINI, "mini-id"), ("trial__verifier__trial", BASE, "base-id")]
            for session, ref, image_id in cases:
                env = ssb_docker.SSBDockerEnvironment(
                    environment_dir=Path(tmp), environment_name="test", trial_paths=TrialPaths(trial_dir=Path(tmp)),
                    session_id=session, task_env_config=config, image=MINI)
                env._select_local_image(False)
                self.assertEqual(env.selected_image, ref)
                self.assertEqual(env._env_vars.prebuilt_image_name, image_id)
                self.assertEqual(env.preinstalled_harnesses, {"mini-swe-agent": "2.4.6"} if ref == MINI else {})
                with self.assertRaisesRegex(ValueError, "manually"):
                    env._select_local_image(True)
            self.assertEqual(config.docker_image, BASE)

    def test_preinstalled_mini_verifies_version_without_installing(self):
        agent = SpreadsheetMiniSweAgent.__new__(SpreadsheetMiniSweAgent)
        agent._version = None
        agent.logger = Mock()
        agent.install_on_other_backends = AsyncMock()
        env = SimpleNamespace(selected_image=MINI, preinstalled_harnesses={"mini-swe-agent": "2.4.6"},
                              exec=AsyncMock(return_value=SimpleNamespace(return_code=0, stdout="2.4.6")))
        asyncio.run(agent.install(env))
        env.exec.assert_awaited_once_with(command=agent.image_version_command())
        self.assertEqual(agent._version, "2.4.6")

        agent._version = "1.0.0"
        with self.assertRaisesRegex(RuntimeError, "requests 1.0.0"):
            asyncio.run(agent.install(env))
        self.assertEqual(env.exec.await_count, 1)
        agent.install_on_other_backends.assert_not_awaited()
