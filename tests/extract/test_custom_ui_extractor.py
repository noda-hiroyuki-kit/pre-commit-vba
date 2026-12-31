# Copyright (c) 2026 Noda Hiroyuki
"""Tests for CustomUiExtractor class."""

from __future__ import annotations

from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from collections.abc import Generator

import logging
import os
import shutil
import subprocess
import sys
import textwrap
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

import pytest

from src.pre_commit_vba import pre_commit_vba
from src.pre_commit_vba.pre_commit_vba import (
    CustomUiExtractor,
    SettingsCommonFolder,
    SettingsFoldersHandleOffice,
)


class TestCustomUiExtractor:
    """Tests for CustomUiExtractor class."""

    @pytest.fixture(scope="class")
    @classmethod
    def sut(cls) -> Generator[CustomUiExtractor]:
        """Act first this tests."""
        common_folder = SettingsCommonFolder(
            Path(
                Path.cwd(),
                "tests",
                "excel",
                "extract",
                "with_codes",
                "v0.0.1-alpha",
                "test.xlsm",
            ),
            ".test",
            include_extension=True,
        )
        settings = SettingsFoldersHandleOffice(
            settings_common_folder=common_folder,
            export_folder="",
            custom_ui_folder="customUI",
            code_folder="",
        )
        if Path.is_dir(settings.common_folder):
            shutil.rmtree(settings.common_folder)
        yield CustomUiExtractor(settings)
        shutil.rmtree(settings.common_folder)

    def test_exists_custom_ui_14_xml_file(self, sut: CustomUiExtractor) -> None:  # noqa: ARG002
        """Test that customUI14.xml file exists."""
        expected_file = Path(
            Path.cwd(),
            "tests",
            "excel",
            "extract",
            "with_codes",
            "v0.0.1-alpha",
            "test.xlsm.test",
            "customUI",
            "customUI14.xml",
        )
        assert Path.is_file(expected_file)  # noqa: S101

    def test_custom_ui_folder_not_created_when_no_custom_ui_files(self) -> None:
        """Test that custom_ui_folder is not created
        when no custom UI files are present.
        """  # noqa: D205
        workbook_path = Path(
            "tests",
            "excel",
            "extract",
            "with_codes",
            "no_custom_ui",
            "no_custom_ui.xlsm",
        )
        common_folder = SettingsCommonFolder(workbook_path, ".test")
        settings = SettingsFoldersHandleOffice(
            settings_common_folder=common_folder,
            export_folder="",
            custom_ui_folder="customUI",
            code_folder="",
        )
        if settings.common_folder.exists():
            shutil.rmtree(settings.common_folder)

        CustomUiExtractor(settings)

        assert not settings.custom_ui_folder.exists()  # noqa: S101

    @pytest.mark.parametrize(
        "names",
        [
            ("customUI14.xml", "customUI.xml"),
            ("customUI14.xml",),
            (),
        ],
    )
    def test_reads_custom_ui_files_with_one_archive_open(
        self, tmp_path: Path, names: tuple[str, ...]
    ) -> None:
        """Extract each available Custom UI file without reopening the archive."""
        workbook = tmp_path / "test.xlsm"
        with ZipFile(workbook, "w") as archive:
            for name in names:
                archive.writestr(f"customUI/{name}", name.encode())
        settings = SettingsFoldersHandleOffice(
            SettingsCommonFolder(workbook, ".VBA"), "", "customUI", ""
        )

        with mock.patch.object(pre_commit_vba, "ZipFile", wraps=ZipFile) as opens:
            CustomUiExtractor(settings)

        assert opens.call_count == 1  # noqa: S101
        assert settings.custom_ui_folder.exists() == bool(names)  # noqa: S101
        for name in names:
            assert (settings.custom_ui_folder / name).read_bytes() == name.encode()  # noqa: S101

    def test_logs_japanese_workbook_filename_without_mojibake(
        self, caplog: pytest.LogCaptureFixture
    ) -> None:
        """Issue121: log output should keep Japanese workbook filename."""
        workbook_path = Path(
            "tests", "excel", "fixtures", "issue121", "Issue121_日本語.xlsm"
        )
        common_folder = SettingsCommonFolder(workbook_path, ".test")
        settings = SettingsFoldersHandleOffice(
            settings_common_folder=common_folder,
            export_folder="",
            custom_ui_folder="customUI",
            code_folder="",
        )
        if settings.common_folder.exists():
            shutil.rmtree(settings.common_folder)

        try:
            caplog.set_level(logging.INFO)
            CustomUiExtractor(settings)

            expected_log_14 = "customUI14.xml does not exists in Issue121_日本語.xlsm"
            expected_log = "customUI.xml does not exists in Issue121_日本語.xlsm"
            assert expected_log_14 in caplog.text  # noqa: S101
            assert expected_log in caplog.text  # noqa: S101
        finally:
            if settings.common_folder.exists():
                shutil.rmtree(settings.common_folder)

    @pytest.mark.skipif(
        sys.platform != "win32", reason="Windows specific encoding behavior"
    )
    def test_japanese_filename_is_readable_by_utf8_consumers(self) -> None:
        """Issue121: UTF-8 consumers should read Japanese filename without mojibake."""
        workbook_path = Path(
            "tests", "excel", "fixtures", "issue121", "Issue121_日本語.xlsm"
        )
        common_folder = SettingsCommonFolder(workbook_path, ".test")
        settings = SettingsFoldersHandleOffice(
            settings_common_folder=common_folder,
            export_folder="",
            custom_ui_folder="customUI",
            code_folder="",
        )
        script = textwrap.dedent(
            """
            from pathlib import Path
            from src.pre_commit_vba.pre_commit_vba import (
                CustomUiExtractor,
                SettingsCommonFolder,
                SettingsFoldersHandleOffice,
            )

            workbook_path = Path(
                "tests",
                "excel",
                "fixtures",
                "issue121",
                "Issue121_日本語.xlsm",
            )
            common_folder = SettingsCommonFolder(workbook_path, ".test")
            settings = SettingsFoldersHandleOffice(
                settings_common_folder=common_folder,
                export_folder="",
                custom_ui_folder="customUI",
                code_folder="",
            )
            if settings.common_folder.exists():
                import shutil

                shutil.rmtree(settings.common_folder)
            CustomUiExtractor(settings)
            """
        )
        env = os.environ.copy()
        env["PYTHONUTF8"] = "0"
        env["PYTHONIOENCODING"] = "cp932"

        if settings.common_folder.exists():
            shutil.rmtree(settings.common_folder)

        try:
            process = subprocess.run(  # noqa: S603
                [sys.executable, "-c", script],
                check=False,
                capture_output=True,
                cwd=Path.cwd(),
                env=env,
            )

            stderr_utf8 = process.stderr.decode("utf-8", errors="replace")
            assert process.returncode == 0, stderr_utf8  # noqa: S101

            expected_log = "customUI14.xml does not exists in Issue121_日本語.xlsm"
            assert expected_log in stderr_utf8  # noqa: S101
        finally:
            if settings.common_folder.exists():
                shutil.rmtree(settings.common_folder)
