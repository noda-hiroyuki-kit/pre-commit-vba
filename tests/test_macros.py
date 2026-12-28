# Copyright (c) 2026 Noda Hiroyuki
"""Tests for documentation macros."""
# ruff: noqa: S101
# cspell:ignore adrienverge

import json
import runpy
import textwrap
import tomllib
import urllib.error
import urllib.request
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

import jinja2
import pytest
import yaml

PROJECT_ROOT = Path(__file__).resolve().parents[1]
CSPELL_REPO = "https://github.com/streetsidesoftware/cspell-cli"
YAMLLINT_REPO = "https://github.com/adrienverge/yamllint.git"
SETUP_PAGE = "demo/step-04/setup-dev-environment.md"


@pytest.mark.parametrize("language", ["en", "ja"])
@pytest.mark.parametrize(
    ("repo_url", "repository"),
    [
        (CSPELL_REPO, "streetsidesoftware/cspell-cli"),
        (YAMLLINT_REPO, "adrienverge/yamllint"),
    ],
)
def test_prek_example_uses_latest_releases_on_each_build(
    language: str, repo_url: str, repository: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Render the actual configuration example with fresh release tags."""
    tags = {
        "streetsidesoftware/cspell-cli": "v99.1.0",
        "adrienverge/yamllint": "v88.1.0",
    }
    requested: list[str] = []

    def fake_urlopen(
        url: str | urllib.request.Request, *args: object, **kwargs: object
    ) -> BytesIO:
        del args, kwargs
        url_string = url.full_url if isinstance(url, urllib.request.Request) else url
        for release_repo, tag in tags.items():
            if (
                url_string
                == f"https://api.github.com/repos/{release_repo}/releases/latest"
            ):
                requested.append(release_repo)
                return BytesIO(json.dumps({"tag_name": tag}).encode("utf-8"))
        msg = f"Unexpected URL: {url_string}"
        raise AssertionError(msg)

    monkeypatch.setattr(urllib.request, "urlopen", fake_urlopen)
    define_env = runpy.run_path(str(PROJECT_ROOT / "macros.py"))["define_env"]
    page = (
        PROJECT_ROOT
        / "docs"
        / language
        / "docs"
        / "demo"
        / "step-04"
        / "setup-dev-environment.md"
    ).read_text(encoding="utf-8")
    example = textwrap.dedent(
        page.split('```toml title="prek.toml"\n', 1)[1].split("```", 1)[0]
    )
    project_version = tomllib.loads(
        (PROJECT_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    )["project"]["version"]

    for cspell_tag, yamllint_tag in [
        ("v99.1.0", "v88.1.0"),
        ("v99.2.0", "v88.2.0"),
    ]:
        tags.update(
            {
                "streetsidesoftware/cspell-cli": cspell_tag,
                "adrienverge/yamllint": yamllint_tag,
            }
        )
        requested.clear()
        env = SimpleNamespace(variables={}, page=SimpleNamespace(path=SETUP_PAGE))
        define_env(env)
        config = tomllib.loads(jinja2.Template(example).render(**env.variables))
        repos = {repo["repo"]: repo for repo in config["repos"]}

        assert repos[repo_url]["rev"] == tags[repository]
        assert repos["https://github.com/noda-hiroyuki-kit/pre-commit-vba"]["rev"] == (
            f"v{project_version}"
        )
        assert set(requested) == set(tags)


def test_release_requests_are_limited_to_setup_pages(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Fetch each release once per language, even when other pages reload macros."""
    tags = {
        "streetsidesoftware/cspell-cli": "v99.1.0",
        "adrienverge/yamllint": "v88.1.0",
    }
    requested: list[str] = []

    def fake_urlopen(
        url: str | urllib.request.Request, *_args: object, **_kwargs: object
    ) -> BytesIO:
        url_string = url.full_url if isinstance(url, urllib.request.Request) else url
        for repository, tag in tags.items():
            if (
                url_string
                == f"https://api.github.com/repos/{repository}/releases/latest"
            ):
                requested.append(repository)
                return BytesIO(json.dumps({"tag_name": tag}).encode("utf-8"))
        msg = f"Unexpected URL: {url_string}"
        raise AssertionError(msg)

    monkeypatch.setattr(urllib.request, "urlopen", fake_urlopen)
    languages = ("en", "ja")
    for build in range(2):
        tags["streetsidesoftware/cspell-cli"] = f"v99.{build}.0"
        requested.clear()
        for _language in languages:
            for path in (
                "index.md",
                "demo/step-03/index.md",
                SETUP_PAGE,
                "other.md",
                None,
            ):
                define_env = runpy.run_path(str(PROJECT_ROOT / "macros.py"))[
                    "define_env"
                ]
                page = SimpleNamespace(path=path) if path is not None else None
                env = SimpleNamespace(variables={}, page=page)
                define_env(env)
                assert "project_version" in env.variables
                if path == SETUP_PAGE:
                    assert (
                        env.variables["cspell_version"]
                        == tags["streetsidesoftware/cspell-cli"]
                    )
                    assert (
                        env.variables["yamllint_version"]
                        == tags["adrienverge/yamllint"]
                    )
                else:
                    assert "cspell_version" not in env.variables
                    assert "yamllint_version" not in env.variables
        assert requested.count("streetsidesoftware/cspell-cli") == len(languages)
        assert requested.count("adrienverge/yamllint") == len(languages)


@pytest.mark.parametrize("release", [{}, {"tag_name": ""}, {"tag_name": 1}, []])
def test_invalid_release_tag_is_reported(
    release: object, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Reject missing or invalid tags instead of generating an invalid rev."""
    monkeypatch.setattr(
        urllib.request,
        "urlopen",
        lambda *_args, **_kwargs: BytesIO(json.dumps(release).encode("utf-8")),
    )
    macros = runpy.run_path(str(PROJECT_ROOT / "macros.py"))

    with pytest.raises(macros["InvalidReleaseTagError"], match="owner/repo"):
        macros["get_latest_release_tag"]("owner/repo")


def test_release_request_failure_is_reported(monkeypatch: pytest.MonkeyPatch) -> None:
    """Propagate request failures instead of using a stale revision."""

    def fail_request(*args: object, **kwargs: object) -> None:
        del args, kwargs
        message = "unavailable"
        raise urllib.error.URLError(message)

    monkeypatch.setattr(urllib.request, "urlopen", fail_request)
    macros = runpy.run_path(str(PROJECT_ROOT / "macros.py"))

    with pytest.raises(urllib.error.URLError, match="unavailable"):
        macros["get_latest_release_tag"]("owner/repo")


@pytest.mark.parametrize(
    ("gh_token", "github_token", "expected"),
    [
        (None, None, None),
        ("test-gh-token", None, "Bearer test-gh-token"),
        (None, "test-github-token", "Bearer test-github-token"),
        ("test-gh-token", "test-github-token", "Bearer test-gh-token"),
        ("", "test-github-token", "Bearer test-github-token"),
    ],
)
def test_release_request_uses_optional_github_token(
    gh_token: str | None,
    github_token: str | None,
    expected: str | None,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Use a provided token without requiring authentication for public releases."""
    for name, value in (("GH_TOKEN", gh_token), ("GITHUB_TOKEN", github_token)):
        if value is None:
            monkeypatch.delenv(name, raising=False)
        else:
            monkeypatch.setenv(name, value)

    def fake_urlopen(
        request: urllib.request.Request, *_args: object, **_kwargs: object
    ) -> BytesIO:
        assert request.get_header("Authorization") == expected
        return BytesIO(b'{"tag_name": "v1.2.3"}')

    monkeypatch.setattr(urllib.request, "urlopen", fake_urlopen)
    macros = runpy.run_path(str(PROJECT_ROOT / "macros.py"))
    assert macros["get_latest_release_tag"]("owner/repo") == "v1.2.3"


def test_documentation_build_receives_github_token() -> None:
    """Expose the workflow token only to the documentation build step."""
    workflow = yaml.safe_load(
        (PROJECT_ROOT / ".github" / "workflows" / "docs.yml").read_text(
            encoding="utf-8"
        )
    )
    steps = workflow["jobs"]["deploy"]["steps"]
    build = next(step for step in steps if step.get("name") == "Build documentation")
    assert build["env"]["GITHUB_TOKEN"] == "${{ github.token }}"  # noqa: S105
