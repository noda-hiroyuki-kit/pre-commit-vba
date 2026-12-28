# Copyright (c) 2026 Noda Hiroyuki
"""Zensical macros for syncing documentation versions."""
# cspell:ignore adrienverge

import json
import os
import tomllib
import urllib.request
from pathlib import Path
from typing import Protocol


class InvalidReleaseTagError(RuntimeError):
    """Raised when a GitHub release has no valid tag."""

    def __init__(self, repository: str) -> None:
        """Identify the repository with an invalid release."""
        super().__init__(f"Latest release for {repository} has no valid tag_name")


class MissingProjectSectionError(RuntimeError):
    """Raised when pyproject.toml is missing or has an invalid [project] table."""

    def __init__(self) -> None:
        """Initialize with a clear missing-or-invalid-project-table message."""
        super().__init__("pyproject.toml is missing a valid [project] table")


class InvalidProjectVersionError(RuntimeError):
    """Raised when [project].version is missing or not a string."""

    def __init__(self) -> None:
        """Initialize with a clear invalid-version message."""
        super().__init__("[project].version must be a string in pyproject.toml")


class Page(Protocol):
    """Page information used to identify the setup guide."""

    path: str


class MacrosEnv(Protocol):
    """Minimal interface required by define_env."""

    page: Page | None
    variables: dict[str, str]


def get_latest_release_tag(repository: str) -> str:
    """Return the latest published GitHub release tag for a repository."""
    headers = {
        "Accept": "application/vnd.github+json",
        "User-Agent": "pre-commit-vba-docs",
    }
    token = os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN")
    if token:
        headers["Authorization"] = f"Bearer {token}"
    request = urllib.request.Request(
        f"https://api.github.com/repos/{repository}/releases/latest",
        headers=headers,
    )
    with urllib.request.urlopen(request, timeout=10) as response:  # noqa: S310
        release = json.load(response)
    if not isinstance(release, dict):
        raise InvalidReleaseTagError(repository)
    tag = release.get("tag_name")
    if not isinstance(tag, str) or not tag.strip():
        raise InvalidReleaseTagError(repository)
    return tag


def define_env(env: MacrosEnv) -> None:
    """Define variables and macros."""
    pyproject = Path(__file__).resolve().parent / "pyproject.toml"
    data = tomllib.loads(pyproject.read_text(encoding="utf-8"))

    project = data.get("project")
    if not isinstance(project, dict):
        raise MissingProjectSectionError

    version = project.get("version")
    if not isinstance(version, str):
        raise InvalidProjectVersionError

    env.variables["project_version"] = version
    if (
        env.page is not None
        and env.page.path == "demo/step-04/setup-dev-environment.md"
    ):
        env.variables["cspell_version"] = get_latest_release_tag(
            "streetsidesoftware/cspell-cli"
        )
        env.variables["yamllint_version"] = get_latest_release_tag(
            "adrienverge/yamllint"
        )
