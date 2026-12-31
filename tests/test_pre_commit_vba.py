# Copyright (c) 2026 Noda Hiroyuki
"""Test module for pre-commit-vba script."""

from __future__ import annotations

import importlib.util
import logging
import multiprocessing
import queue
import re
import runpy
import shutil
import struct
import subprocess
import tempfile
import time
import tomllib
import typing
from logging import DEBUG
from pathlib import Path
from typing import TYPE_CHECKING
from unittest import mock
from zipfile import ZipFile

import pytest
from typer.testing import CliRunner

from src.pre_commit_vba import pre_commit_vba
from src.pre_commit_vba.pre_commit_vba import app

if TYPE_CHECKING:
    from collections.abc import Callable, Generator
    from multiprocessing.connection import Connection

    from click.testing import Result

try:
    from win32com.client import DispatchEx
except ModuleNotFoundError:
    DispatchEx = None

runner = CliRunner()


class TestWindowsOnlyImportError:
    """Tests for WindowsOnlyImportError message."""

    def test_message_is_windows_only_hint(self) -> None:
        """Error message should guide users to Windows/pywin32 setup."""
        error = pre_commit_vba.WindowsOnlyImportError()
        expected = (
            "pre-commit-vba requires pywin32 (Windows only). "
            "Install it on Windows or run this hook on a Windows runner."
        )
        assert str(error) == expected  # noqa: S101

    def test_get_dispatch_ex_raises_when_dispatch_ex_is_missing(self) -> None:
        """get_dispatch_ex should raise when pywin32 import is unavailable."""
        with (
            mock.patch.object(pre_commit_vba, "DispatchEx", None),
            pytest.raises(pre_commit_vba.WindowsOnlyImportError),
        ):
            pre_commit_vba.get_dispatch_ex()

    def test_dispatch_ex_is_none_when_win32com_client_import_fails(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Module import fallback should set DispatchEx to None."""
        original_import = __import__

        def _patched_import(
            name: str,
            globals_dict: dict[str, object] | None = None,
            locals_dict: dict[str, object] | None = None,
            from_list: tuple[str, ...] = (),
            level: int = 0,
        ) -> object:
            if name == "win32com.client":
                raise ModuleNotFoundError(name)
            return original_import(name, globals_dict, locals_dict, from_list, level)

        monkeypatch.setattr("builtins.__import__", _patched_import)

        module_path = Path(pre_commit_vba.__file__)
        module_name = "_test_pre_commit_vba_missing_win32com"
        spec = importlib.util.spec_from_file_location(module_name, module_path)

        assert spec is not None  # noqa: S101
        assert spec.loader is not None  # noqa: S101

        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)

        assert module.DispatchEx is None  # noqa: S101


class TestWordApplicationSetup:
    """Tests for non-interactive Word application setup."""

    def test_get_noninteractive_word_app_configures_word(self) -> None:
        """Word should be hidden, silent, and have macros disabled."""
        word_app = mock.Mock()
        dispatch_ex = mock.Mock(return_value=word_app)

        with mock.patch.object(
            pre_commit_vba, "get_dispatch_ex", return_value=dispatch_ex
        ):
            result = pre_commit_vba.get_noninteractive_word_app()

        assert result is word_app  # noqa: S101
        dispatch_ex.assert_called_once_with("Word.Application")
        assert word_app.Visible is False  # noqa: S101
        assert word_app.DisplayAlerts is False  # noqa: S101
        assert (  # noqa: S101
            word_app.AutomationSecurity
            == pre_commit_vba.constants.mso_automation_security_force_disable
        )


class TestPowerPointApplicationSetup:
    """Tests for non-interactive PowerPoint application setup."""

    def test_get_noninteractive_powerpoint_app_configures_alerts(self) -> None:
        """PowerPoint should use its no-alert enum value."""
        powerpoint_app = mock.Mock()
        dispatch_ex = mock.Mock(return_value=powerpoint_app)

        with mock.patch.object(
            pre_commit_vba, "get_dispatch_ex", return_value=dispatch_ex
        ):
            result = pre_commit_vba.get_noninteractive_powerpoint_app()

        assert result is powerpoint_app  # noqa: S101
        dispatch_ex.assert_called_once_with("PowerPoint.Application")
        assert (  # noqa: S101
            powerpoint_app.DisplayAlerts == pre_commit_vba.constants.ppAlertsNone
        )
        assert (  # noqa: S101
            powerpoint_app.AutomationSecurity
            == pre_commit_vba.constants.mso_automation_security_force_disable
        )


class TestMainEntryPoint:
    """Tests for module main entry point behavior."""

    def test_module_main_invokes_app(self, monkeypatch: pytest.MonkeyPatch) -> None:
        """Running module as __main__ should call app()."""
        invoked = {"called": False}

        class _FakeTyperApp:
            def __init__(self, *_args: object, **_kwargs: object) -> None:
                pass

            def command(
                self, *_args: object, **_kwargs: object
            ) -> Callable[[object], object]:
                def _decorator(func: object) -> object:
                    return func

                return _decorator

            def __call__(self) -> None:
                invoked["called"] = True

        module_path = Path(pre_commit_vba.__file__)
        monkeypatch.setattr("typer.Typer", _FakeTyperApp)

        runpy.run_path(str(module_path), run_name="__main__")

        assert invoked["called"] is True  # noqa: S101


class TestSettingsCommonFolder:
    """Tests for SettingsCommonFolder path generation."""

    def test_constructor_requires_an_office_file_path(self) -> None:
        """The constructor should reject missing path arguments."""
        with pytest.raises(TypeError):
            pre_commit_vba.SettingsCommonFolder()

    def test_legacy_workbook_path_keyword_is_supported(self) -> None:
        """The former constructor keyword should remain supported."""
        settings = pre_commit_vba.SettingsCommonFolder(
            workbook_path=Path("tests", "sample.xlsm"), folder_suffix=".VBA"
        )

        assert settings.office_file_path == Path("tests", "sample.xlsm")  # noqa: S101
        assert settings.workbook_path == Path("tests", "sample.xlsm")  # noqa: S101

    def test_common_folder_uses_stem_when_include_extension_is_false(self) -> None:
        """When include_extension is False, extension should be excluded."""
        settings = pre_commit_vba.SettingsCommonFolder(
            Path("tests", "sample.workbook.xlsm"), ".VBA", include_extension=False
        )

        expected = Path("tests", "sample.VBA")
        assert settings.common_folder == expected  # noqa: S101


class TestIsOfficeFile:
    """Tests for Office file detection."""

    @pytest.mark.parametrize("suffix", [".XLTM", ".xlsm", ".XLSM", ".xltm", ".xlam"])
    def test_returns_true_for_supported_excel_extension(self, suffix: str) -> None:
        """Supported Excel extensions should be recognized regardless of case."""
        assert pre_commit_vba.is_excel_file(Path(f"workbook{suffix}")) is True  # noqa: S101
        assert pre_commit_vba.is_office_file(Path(f"workbook{suffix}")) is True  # noqa: S101

    @pytest.mark.parametrize("suffix", [".docm", ".DOCM", ".dotm"])
    def test_returns_true_for_supported_word_extension(self, suffix: str) -> None:
        """Supported Word extensions should be recognized regardless of case."""
        assert pre_commit_vba.is_word_file(Path(f"document{suffix}")) is True  # noqa: S101
        assert pre_commit_vba.is_office_file(Path(f"document{suffix}")) is True  # noqa: S101

    @pytest.mark.parametrize("suffix", [".pptm", ".PPTM", ".potm"])
    def test_returns_true_for_supported_powerpoint_extension(self, suffix: str) -> None:
        """Supported PowerPoint extensions should be recognized regardless of case."""
        assert (  # noqa: S101
            pre_commit_vba.is_powerpoint_file(Path(f"presentation{suffix}")) is True
        )
        assert (  # noqa: S101
            pre_commit_vba.is_office_file(Path(f"presentation{suffix}")) is True
        )

    def test_returns_false_for_unsupported_powerpoint_addin_extension(self) -> None:
        """PowerPoint add-ins should not be treated as supported Office files."""
        assert pre_commit_vba.is_powerpoint_file(Path("presentation.ppam")) is False  # noqa: S101
        assert pre_commit_vba.is_office_file(Path("presentation.ppam")) is False  # noqa: S101

    def test_returns_false_for_legacy_xls_extension(self) -> None:
        """Legacy binary XLS should not be advertised as supported VBA input."""
        assert pre_commit_vba.is_excel_file(Path("workbook.xls")) is False  # noqa: S101
        assert pre_commit_vba.is_office_file(Path("workbook.xls")) is False  # noqa: S101

    @pytest.mark.parametrize("suffix", [".xlsx", ".docx", ".csv", ".xlsm.bak", ""])
    def test_returns_false_for_unsupported_extension(self, suffix: str) -> None:
        """Unsupported extensions should not be recognized as Office files."""
        assert pre_commit_vba.is_office_file(Path(f"workbook{suffix}")) is False  # noqa: S101

    def test_legacy_excel_api_aliases_remain_available(self) -> None:
        """Older public names should remain importable as compatibility aliases."""
        assert (  # noqa: S101
            pre_commit_vba.SettingsFoldersHandleExcel
            is pre_commit_vba.SettingsFoldersHandleOffice
        )
        assert (  # noqa: S101
            pre_commit_vba.SettingsOptionsHandleExcel
            is pre_commit_vba.SettingsOptionsHandleOffice
        )
        assert pre_commit_vba.ExcelCustomUiExtractor is pre_commit_vba.CustomUiExtractor  # noqa: S101
        assert (  # noqa: S101
            pre_commit_vba.get_workbook_version
            is pre_commit_vba.get_office_file_version
        )
        assert (  # noqa: S101
            pre_commit_vba.extract_vba_code_from_workbooks
            is pre_commit_vba.extract_vba_code_from_office_files
        )

    def test_legacy_settings_handle_workbook_path_property_is_supported(self) -> None:
        """The former settings handle property should remain supported."""
        common_folder = pre_commit_vba.SettingsCommonFolder(
            workbook_path=Path("tests", "sample.xlsm"), folder_suffix=".VBA"
        )
        settings = pre_commit_vba.SettingsFoldersHandleExcel(
            common_folder, "export", "customUI", "code"
        )

        assert settings.workbook_path == Path("tests", "sample.xlsm")  # noqa: S101


class TestHasVbaCode:
    """Tests for VBA project presence detection."""

    def test_returns_false_for_an_invalid_zip_file(self, tmp_path: Path) -> None:
        """Invalid Office containers should be treated as VBA-free."""
        invalid_file = tmp_path / "invalid.xlsm"
        invalid_file.write_bytes(b"not a zip archive")

        assert pre_commit_vba.has_vba_code(invalid_file) is False  # noqa: S101


@pytest.mark.parametrize(
    "fixture_path",
    [
        Path(
            "tests",
            "excel",
            "check",
            "withoutRubberduck",
            "WithoutRubberduckAddinReferences.xlsm",
        ),
        Path(
            "tests",
            "word",
            "check",
            "withoutRubberduck",
            "WithoutRubberduckAddinReferences.docm",
        ),
        Path(
            "tests",
            "powerpoint",
            "check",
            "withoutRubberduck",
            "withoutRubberduck.pptm",
        ),
    ],
)
def test_check_opens_archive_once(tmp_path: Path, fixture_path: Path) -> None:
    """VBA and Rubberduck checks should reuse the same Office archive."""
    shutil.copy2(fixture_path, tmp_path / fixture_path.name)
    archives: list[ZipFile] = []

    def open_archive(path: Path, mode: str = "r") -> ZipFile:
        archive = ZipFile(path, mode)
        archives.append(archive)
        return archive

    def get_version(
        _path: Path, _applications: pre_commit_vba.OfficeApplications
    ) -> str:
        assert len(archives) == 1  # noqa: S101
        assert archives[0].fp is None  # noqa: S101
        return "v1.2.3"

    with (
        mock.patch.object(pre_commit_vba, "ZipFile", side_effect=open_archive) as opens,
        mock.patch.object(
            pre_commit_vba, "get_version_from_branch_name", return_value="1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba, "get_office_file_version", side_effect=get_version
        ),
    ):
        result = runner.invoke(app, ["check", "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101
    assert opens.call_count == 1  # noqa: S101


@pytest.mark.parametrize("content", ["corrupt_zip", "no_vba", "corrupt_vba"])
def test_check_handles_invalid_or_missing_vba_data(
    tmp_path: Path, content: str
) -> None:
    """Keep the existing check behavior for unusable Office and VBA data."""
    workbook = tmp_path / "test.xlsm"
    if content == "corrupt_zip":
        workbook.write_bytes(b"not a zip archive")
    else:
        with ZipFile(workbook, "w") as archive:
            if content == "corrupt_vba":
                archive.writestr("xl/vbaProject.bin", b"not an OLE file")

    with (
        mock.patch.object(
            pre_commit_vba, "get_version_from_branch_name", return_value="1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba, "get_office_file_version", return_value="v1.2.3"
        ) as get_version,
    ):
        result = runner.invoke(app, ["check", "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101
    assert get_version.call_count == (1 if content == "corrupt_vba" else 0)  # noqa: S101


@pytest.mark.parametrize(
    "office_type",
    [
        (".xlsm", "get_noninteractive_excel_app", "Workbooks", "xl/vbaProject.bin"),
        (".docm", "get_noninteractive_word_app", "Documents", "word/vbaProject.bin"),
        (
            ".pptm",
            "get_noninteractive_powerpoint_app",
            "Presentations",
            "ppt/vbaProject.bin",
        ),
    ],
)
@pytest.mark.parametrize("command", ["extract", "check"])
def test_command_reuses_office_application(
    tmp_path: Path,
    office_type: tuple[str, str, str, str],
    command: str,
) -> None:
    """Multiple files share one application but each document is closed."""
    extension, getter, collection, project_path = office_type
    for name in ("first", "second"):
        with ZipFile(tmp_path / f"{name}{extension}", "w") as archive:
            archive.writestr(project_path, b"dummy")
    documents = [mock.Mock(), mock.Mock()]
    for document in documents:
        document.VBProject.VBComponents = []
        document.BuiltinDocumentProperties.return_value = "v1.2.3"
    application = mock.Mock()
    getattr(application, collection).Open.side_effect = documents

    with (
        mock.patch.object(pre_commit_vba, getter, return_value=application) as start,
        mock.patch.object(pre_commit_vba, "CustomUiExtractor"),
        mock.patch.object(pre_commit_vba, "Utf8Converter"),
        mock.patch.object(pre_commit_vba, "add_to_staging"),
        mock.patch.object(
            pre_commit_vba, "get_current_branch_name", return_value="release/v1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba, "has_rubberduck_addin_references", return_value=False
        ),
    ):
        result = runner.invoke(app, [command, "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101
    start.assert_called_once_with()
    assert getattr(application, collection).Open.call_count == len(documents)  # noqa: S101
    for document in documents:
        if extension == ".pptm":
            document.Close.assert_called_once_with()
        else:
            document.Close.assert_called_once_with(SaveChanges=False)
    application.Quit.assert_called_once_with()


@pytest.mark.parametrize("command", ["extract", "check"])
def test_command_quits_reused_application_on_open_failure(
    tmp_path: Path, command: str
) -> None:
    """The application is closed when a later document cannot be opened."""
    for name in ("first", "second"):
        with ZipFile(tmp_path / f"{name}.xlsm", "w") as archive:
            archive.writestr("xl/vbaProject.bin", b"dummy")
    document = mock.Mock()
    document.VBProject.VBComponents = []
    document.BuiltinDocumentProperties.return_value = "v1.2.3"
    application = mock.Mock()
    application.Workbooks.Open.side_effect = [document, OSError("open failed")]

    with (
        mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", return_value=application
        ),
        mock.patch.object(pre_commit_vba, "CustomUiExtractor"),
        mock.patch.object(pre_commit_vba, "Utf8Converter"),
        mock.patch.object(pre_commit_vba, "add_to_staging"),
        mock.patch.object(
            pre_commit_vba, "get_current_branch_name", return_value="release/v1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba, "has_rubberduck_addin_references", return_value=False
        ),
    ):
        result = runner.invoke(app, [command, "--target-path", str(tmp_path)])

    assert isinstance(result.exception, OSError)  # noqa: S101
    document.Close.assert_called_once_with(SaveChanges=False)
    application.Quit.assert_called_once_with()


@pytest.mark.parametrize("command", ["extract", "check"])
def test_command_restarts_application_after_document_close_failure(
    tmp_path: Path, command: str
) -> None:
    """A failed document close must not leave the next file in the same instance."""
    for name in ("first", "second"):
        with ZipFile(tmp_path / f"{name}.xlsm", "w") as archive:
            archive.writestr("xl/vbaProject.bin", b"dummy")
    documents = [mock.Mock(), mock.Mock()]
    for document in documents:
        document.VBProject.VBComponents = []
        document.BuiltinDocumentProperties.return_value = "v1.2.3"
    documents[0].Close.side_effect = OSError("close failed")
    applications = [mock.Mock(), mock.Mock()]
    for application, document in zip(applications, documents, strict=True):
        application.Workbooks.Open.return_value = document

    with (
        mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", side_effect=applications
        ) as start,
        mock.patch.object(pre_commit_vba, "CustomUiExtractor"),
        mock.patch.object(pre_commit_vba, "Utf8Converter"),
        mock.patch.object(pre_commit_vba, "add_to_staging"),
        mock.patch.object(
            pre_commit_vba, "get_current_branch_name", return_value="release/v1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba, "has_rubberduck_addin_references", return_value=False
        ),
    ):
        result = runner.invoke(app, [command, "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101
    assert start.call_count == len(applications)  # noqa: S101
    for application, document in zip(applications, documents, strict=True):
        application.Workbooks.Open.assert_called_once()
        document.Close.assert_called_once_with(SaveChanges=False)
        application.Quit.assert_called_once_with()


@pytest.mark.parametrize("command", ["extract", "check"])
def test_command_quits_application_on_early_exit(tmp_path: Path, command: str) -> None:
    """An early failure after opening a document must still quit the application."""
    for name in ("first", "second"):
        with ZipFile(tmp_path / f"{name}.xlsm", "w") as archive:
            archive.writestr("xl/vbaProject.bin", b"dummy")
    document = mock.Mock()
    document.VBProject.VBComponents = []
    document.BuiltinDocumentProperties.return_value = "v1.2.3"
    application = mock.Mock()
    application.Workbooks.Open.return_value = document

    with (
        mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", return_value=application
        ),
        mock.patch.object(pre_commit_vba, "CustomUiExtractor"),
        mock.patch.object(pre_commit_vba, "Utf8Converter"),
        mock.patch.object(
            pre_commit_vba,
            "add_to_staging",
            side_effect=pre_commit_vba.AddToStagingError,
        ),
        mock.patch.object(
            pre_commit_vba, "get_current_branch_name", return_value="release/v1.2.3"
        ),
        mock.patch.object(
            pre_commit_vba,
            "has_rubberduck_addin_references",
            side_effect=[False, True],
        ),
    ):
        result = runner.invoke(app, [command, "--target-path", str(tmp_path)])

    assert result.exit_code == 1  # noqa: S101
    document.Close.assert_called_once_with(SaveChanges=False)
    application.Quit.assert_called_once_with()


class TestWordDocumentExtraction:
    """Tests for extracting VBA from Word macro-enabled documents."""

    @pytest.mark.parametrize("fixture_name", ["test-doc.docm", "test-doc.dotm"])
    def test_extract_command_exports_word_fixture(
        self, fixture_name: str, tmp_path: Path
    ) -> None:
        """The Word fixtures should be extracted through Word.Application."""
        fixture_path = Path("tests", "word", "extract", "with_codes", fixture_name)
        target_path = Path(tmp_path, fixture_path.name)
        shutil.copy2(fixture_path, target_path)

        component = mock.Mock()
        component.Name = "Module1"
        component.Type = pre_commit_vba.constants.vbext_ct_StdModule
        component.Export.side_effect = lambda path: path.write_text(
            'Attribute VB_Name = "Module1"\r\n', encoding="cp932"
        )
        document = mock.Mock()
        document.VBProject.VBComponents = [component]
        word_app = mock.Mock()
        word_app.Documents.Open.return_value = document

        with (
            mock.patch.object(
                pre_commit_vba, "get_noninteractive_word_app", return_value=word_app
            ),
            mock.patch.object(pre_commit_vba, "add_to_staging"),
        ):
            result = runner.invoke(app, ["extract", "--target-path", str(tmp_path)])

        assert result.exit_code == 0, result.output  # noqa: S101
        word_app.Documents.Open.assert_called_once_with(
            str(target_path), ReadOnly=True, AddToRecentFiles=False
        )
        component.Export.assert_called_once()
        assert Path(tmp_path, f"{fixture_name}.VBA", "code", "Module1.bas").is_file()  # noqa: S101
        assert Path(  # noqa: S101
            tmp_path, f"{fixture_name}.VBA", "customUI", "customUI14.xml"
        ).is_file()
        document.Close.assert_called_once_with(SaveChanges=False)
        word_app.Quit.assert_called_once()


class TestPowerPointPresentationExtraction:
    """Tests for extracting VBA from PowerPoint macro-enabled presentations."""

    @pytest.mark.parametrize("fixture_name", ["test.pptm", "test.potm"])
    def test_extract_command_exports_powerpoint_fixture(
        self, fixture_name: str, tmp_path: Path
    ) -> None:
        """The PowerPoint fixtures should be extracted.

        Use PowerPoint.Application for extraction.
        """
        fixture_path = Path("tests", "powerpoint", "extract", fixture_name)
        target_path = Path(tmp_path, fixture_path.name)
        shutil.copy2(fixture_path, target_path)

        component = mock.Mock()
        component.Name = "Module1"
        component.Type = pre_commit_vba.constants.vbext_ct_StdModule
        component.Export.side_effect = lambda path: path.write_text(
            'Attribute VB_Name = "Module1"\r\n', encoding="cp932"
        )
        presentation = mock.Mock()
        presentation.VBProject.VBComponents = [component]
        powerpoint_app = mock.Mock()
        powerpoint_app.Presentations.Open.return_value = presentation

        with (
            mock.patch.object(
                pre_commit_vba,
                "get_noninteractive_powerpoint_app",
                return_value=powerpoint_app,
            ),
            mock.patch.object(pre_commit_vba, "add_to_staging"),
        ):
            result = runner.invoke(app, ["extract", "--target-path", str(tmp_path)])

        assert result.exit_code == 0, result.output  # noqa: S101
        powerpoint_app.Presentations.Open.assert_called_once_with(
            str(target_path), ReadOnly=True, WithWindow=False
        )
        component.Export.assert_called_once()
        assert Path(tmp_path, f"{fixture_name}.VBA", "code", "Module1.bas").is_file()  # noqa: S101
        assert Path(  # noqa: S101
            tmp_path, f"{fixture_name}.VBA", "customUI", "customUI14.xml"
        ).is_file()
        presentation.Close.assert_called_once_with()
        powerpoint_app.Quit.assert_called_once()


def _project_version() -> str:
    """Read the project version from pyproject.toml."""
    pyproject_path = Path(Path(__file__).resolve().parents[1], "pyproject.toml")
    with pyproject_path.open("rb") as pyproject_file:
        return str(tomllib.load(pyproject_file)["project"]["version"])


class _ExcelWindowHandle(typing.Protocol):
    Hwnd: int


class _WindowsProcessHandle(typing.Protocol):
    def Close(self) -> None: ...  # noqa: N802


def _tracked_excel_application(
    factory: Callable[[], pre_commit_vba.ExcelApplicationProtocol],
    connection: Connection,
) -> pre_commit_vba.ExcelApplicationProtocol:
    """Register the process belonging to the Excel application created by the test."""
    win32api = pytest.importorskip("win32api")
    win32con = pytest.importorskip("win32con")
    win32process = pytest.importorskip("win32process")
    excel = factory()
    registered = False
    try:
        hwnd = typing.cast("_ExcelWindowHandle", excel).Hwnd
        _, process_id = win32process.GetWindowThreadProcessId(hwnd)
        if isinstance(process_id, bool) or process_id <= 0:
            msg = "Unable to identify the test Excel process"
            raise RuntimeError(msg)
        # Pin the PID until the parent has opened its own process handle.
        handle = win32api.OpenProcess(win32con.SYNCHRONIZE, False, process_id)  # noqa: FBT003
        try:
            current_hwnd = typing.cast("_ExcelWindowHandle", excel).Hwnd
            _, current_process_id = win32process.GetWindowThreadProcessId(current_hwnd)
            if current_hwnd != hwnd or current_process_id != process_id:
                msg = "The test Excel process changed before registration"
                raise RuntimeError(msg)
            connection.send(process_id)
            if connection.recv() != "registered":
                msg = "Unable to register the test Excel process"
                raise RuntimeError(msg)
        finally:
            handle.Close()
        registered = True
        return excel
    finally:
        if not registered:
            pre_commit_vba.cleanup_office_resource(excel.Quit, "application", "Excel")


def _run_extract_issue107_with_cli_runner(
    target_path: str, result_queue: multiprocessing.Queue, connection: Connection
) -> None:
    """Execute extract command through CliRunner and pass result to parent."""
    factory = pre_commit_vba.get_noninteractive_excel_app
    with mock.patch.object(
        pre_commit_vba,
        "get_noninteractive_excel_app",
        side_effect=lambda: _tracked_excel_application(factory, connection),
    ):
        result = runner.invoke(
            app,
            [
                "extract",
                "--target-path",
                target_path,
                "--folder-suffix",
                ".VBA",
                "--export-folder",
                "export",
                "--custom-ui-folder",
                "customUI",
                "--code-folder",
                "code",
                "--enable-folder-annotation",
                "--create-gitignore",
            ],
        )
    result_queue.put((result.exit_code, result.output))


def _run_check_issue107_with_cli_runner(
    target_path: str, result_queue: multiprocessing.Queue, connection: Connection
) -> None:
    """Execute check command through CliRunner and pass result to parent."""
    factory = pre_commit_vba.get_noninteractive_excel_app
    with (
        mock.patch.object(
            pre_commit_vba,
            "get_noninteractive_excel_app",
            side_effect=lambda: _tracked_excel_application(factory, connection),
        ),
        mock.patch.object(
            pre_commit_vba,
            "get_current_branch_name",
            return_value="release/v0.0.1-alpha",
        ),
        mock.patch.object(
            pre_commit_vba, "has_rubberduck_addin_references", return_value=False
        ),
    ):
        result = runner.invoke(app, ["check", "--target-path", target_path])
    result_queue.put((result.exit_code, result.output))


def _stop_process_by_id(process_id: int) -> None:
    """Stop one explicitly identified process."""
    if isinstance(process_id, bool) or process_id <= 0:
        msg = f"Invalid process ID: {process_id}"
        raise ValueError(msg)
    executable = shutil.which("powershell.exe")
    if executable is None:
        msg = "Unable to locate powershell.exe"
        raise FileNotFoundError(msg)
    subprocess.run(  # noqa: S603
        [
            executable,
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            f"Stop-Process -Id {process_id} -ErrorAction Stop",
        ],
        check=True,
        timeout=10,
    )


def _cleanup_tracked_excel(process_id: int, handle: _WindowsProcessHandle) -> None:
    """Close the registered Excel process without targeting other processes."""
    win32event = pytest.importorskip("win32event")
    try:
        state = win32event.WaitForSingleObject(handle, 0)
        if state == win32event.WAIT_OBJECT_0:
            return
        if state != win32event.WAIT_TIMEOUT:
            msg = f"Unable to check test Excel process {process_id}: {state}"
            raise RuntimeError(msg)
        try:
            _stop_process_by_id(process_id)
        except subprocess.CalledProcessError:
            if win32event.WaitForSingleObject(handle, 0) != win32event.WAIT_OBJECT_0:
                raise
        if win32event.WaitForSingleObject(handle, 5000) != win32event.WAIT_OBJECT_0:
            msg = f"Test Excel process {process_id} did not exit"
            raise TimeoutError(msg)
    finally:
        handle.Close()


def _register_test_excel(
    parent: Connection, *, timeout: float = 15
) -> tuple[int, _WindowsProcessHandle]:
    """Pin the Excel process ID before allowing the worker to proceed."""
    win32api = pytest.importorskip("win32api")
    win32con = pytest.importorskip("win32con")
    if not parent.poll(timeout):
        pytest.fail("Test did not identify its Excel process before the timeout")
    try:
        process_id = parent.recv()
    except EOFError:
        pytest.fail("Test exited before identifying its Excel process")
    if (
        not isinstance(process_id, int)
        or isinstance(process_id, bool)
        or process_id <= 0
    ):
        msg = f"Invalid test Excel process ID: {process_id!r}"
        raise RuntimeError(msg)
    try:
        # Holding the process handle prevents PID reuse until cleanup completes.
        handle = win32api.OpenProcess(win32con.SYNCHRONIZE, False, process_id)  # noqa: FBT003
    except OSError, win32api.error:
        parent.send("failed")
        raise
    try:
        parent.send("registered")
    except OSError, EOFError:
        handle.Close()
        raise
    return process_id, handle


def _stop_issue107_worker(process: multiprocessing.Process) -> None:
    """Stop only the worker process started by this test."""
    if process.pid is None:
        msg = "Issue107 worker has no process ID"
        raise RuntimeError(msg)
    try:
        _stop_process_by_id(process.pid)
    except subprocess.CalledProcessError:
        if process.is_alive():
            raise
    process.join(timeout=5)
    if process.is_alive():
        msg = "Issue107 worker did not exit"
        raise TimeoutError(msg)


def _run_issue107_in_child(
    target: Callable[[str, multiprocessing.Queue, Connection], None],
    target_path: Path,
    *,
    timeout: float = 15,
) -> tuple[int, str]:
    """Run a regression test with a handle to its own Excel process."""
    parent, child = multiprocessing.Pipe()
    result_queue = multiprocessing.Queue()
    process = multiprocessing.Process(
        target=target, args=(str(target_path), result_queue, child)
    )
    excel_process_id = None
    excel_handle = None
    started = False
    try:
        deadline = time.monotonic() + timeout
        process.start()
        started = True
        child.close()
        excel_process_id, excel_handle = _register_test_excel(
            parent, timeout=max(0.0, deadline - time.monotonic())
        )
        process.join(timeout=max(0.0, deadline - time.monotonic()))
        if process.is_alive():
            pytest.fail("Issue107 regression test timed out")
        try:
            exit_code, output = result_queue.get(timeout=10)
        except queue.Empty:
            pytest.fail("Issue107 regression test did not publish a result")
        assert process.exitcode == 0, output  # noqa: S101
        return exit_code, output
    finally:
        parent.close()
        child.close()
        try:
            if started and excel_handle is None:
                process.join(timeout=5)
            if started and process.is_alive():
                _stop_issue107_worker(process)
        finally:
            try:
                if excel_handle is not None and excel_process_id is not None:
                    _cleanup_tracked_excel(excel_process_id, excel_handle)
            finally:
                result_queue.close()
                result_queue.join_thread()


def test_tracked_excel_registers_process_from_its_window() -> None:
    """Only the process of the Excel instance returned by the factory is registered."""
    win32api = pytest.importorskip("win32api")
    win32process = pytest.importorskip("win32process")
    excel = mock.Mock()
    excel.Hwnd = 123
    connection = mock.Mock()
    connection.recv.return_value = "registered"
    handle = mock.Mock()
    with (
        mock.patch.object(
            win32process, "GetWindowThreadProcessId", return_value=(12, 345)
        ) as get_process,
        mock.patch.object(win32api, "OpenProcess", return_value=handle),
    ):
        result = _tracked_excel_application(lambda: excel, connection)

    assert result is excel  # noqa: S101
    assert get_process.call_args_list == [mock.call(123), mock.call(123)]  # noqa: S101
    connection.send.assert_called_once_with(345)
    handle.Close.assert_called_once_with()
    excel.Quit.assert_not_called()


def test_tracked_excel_quits_when_registration_fails() -> None:
    """An unregistered application is closed instead of being handed to the test."""
    win32api = pytest.importorskip("win32api")
    win32process = pytest.importorskip("win32process")
    excel = mock.Mock()
    excel.Hwnd = 123
    connection = mock.Mock()
    connection.recv.return_value = "failed"
    with (
        mock.patch.object(
            win32process, "GetWindowThreadProcessId", return_value=(12, 345)
        ),
        mock.patch.object(win32api, "OpenProcess"),
        pytest.raises(RuntimeError, match="Unable to register"),
    ):
        _tracked_excel_application(lambda: excel, connection)
    excel.Quit.assert_called_once_with()


def test_tracked_excel_rejects_changed_process() -> None:
    """A window whose process changes is not registered for termination."""
    win32api = pytest.importorskip("win32api")
    win32process = pytest.importorskip("win32process")
    excel = mock.Mock()
    excel.Hwnd = 123
    connection = mock.Mock()
    handle = mock.Mock()
    with (
        mock.patch.object(
            win32process,
            "GetWindowThreadProcessId",
            side_effect=[(12, 345), (12, 456)],
        ),
        mock.patch.object(win32api, "OpenProcess", return_value=handle),
        pytest.raises(RuntimeError, match="changed before registration"),
    ):
        _tracked_excel_application(lambda: excel, connection)
    connection.send.assert_not_called()
    handle.Close.assert_called_once_with()
    excel.Quit.assert_called_once_with()


def test_registration_reports_process_handle_failure() -> None:
    """A failed process handle lookup is reported to the waiting worker."""
    win32api = pytest.importorskip("win32api")
    parent = mock.Mock()
    parent.poll.return_value = True
    parent.recv.return_value = 345
    error = win32api.error(5, "OpenProcess", "Access denied")
    with (
        mock.patch.object(win32api, "OpenProcess", side_effect=error),
        pytest.raises(win32api.error),
    ):
        _register_test_excel(parent)
    parent.send.assert_called_once_with("failed")


@pytest.mark.parametrize("process_id", [None, 0, -1, True])
def test_registration_rejects_invalid_process_id(process_id: object) -> None:
    """Unverified or invalid IDs are never opened for cleanup."""
    win32api = pytest.importorskip("win32api")
    parent = mock.Mock()
    parent.poll.return_value = True
    parent.recv.return_value = process_id
    with (
        mock.patch.object(win32api, "OpenProcess") as open_process,
        pytest.raises(RuntimeError, match="Invalid test Excel process ID"),
    ):
        _register_test_excel(parent)
    open_process.assert_not_called()


def test_cleanup_stops_only_registered_excel_process() -> None:
    """Cleanup targets the registered PID, not unrelated Excel processes."""
    win32event = pytest.importorskip("win32event")
    handle = mock.Mock()
    with (
        mock.patch.object(
            win32event,
            "WaitForSingleObject",
            side_effect=[win32event.WAIT_TIMEOUT, win32event.WAIT_OBJECT_0],
        ),
        mock.patch(f"{__name__}._stop_process_by_id") as stop,
    ):
        _cleanup_tracked_excel(345, handle)
    stop.assert_called_once_with(345)
    handle.Close.assert_called_once_with()


def test_cleanup_does_not_stop_excel_that_has_exited() -> None:
    """Already-exited processes need no termination."""
    win32event = pytest.importorskip("win32event")
    handle = mock.Mock()
    with (
        mock.patch.object(
            win32event, "WaitForSingleObject", return_value=win32event.WAIT_OBJECT_0
        ),
        mock.patch(f"{__name__}._stop_process_by_id") as stop,
    ):
        _cleanup_tracked_excel(345, handle)
    stop.assert_not_called()
    handle.Close.assert_called_once_with()


def test_cleanup_reports_excel_termination_failure() -> None:
    """A failed termination is reported while the pinned process handle is closed."""
    win32event = pytest.importorskip("win32event")
    handle = mock.Mock()
    error = subprocess.CalledProcessError(1, "Stop-Process")
    with (
        mock.patch.object(
            win32event, "WaitForSingleObject", return_value=win32event.WAIT_TIMEOUT
        ),
        mock.patch(f"{__name__}._stop_process_by_id", side_effect=error),
        pytest.raises(subprocess.CalledProcessError),
    ):
        _cleanup_tracked_excel(345, handle)
    handle.Close.assert_called_once_with()


def test_issue107_timeout_cleans_up_only_the_registered_process(tmp_path: Path) -> None:
    """Timeout cleanup stops the worker and targets its registered Excel instance."""
    win32api = pytest.importorskip("win32api")
    parent, child = mock.Mock(), mock.Mock()
    parent.poll.return_value = True
    parent.recv.return_value = 345
    process = mock.Mock()
    process.pid = 456
    process.is_alive.side_effect = [True, True, False]
    handle = mock.Mock()
    result_queue = mock.Mock()
    with (
        mock.patch.object(multiprocessing, "Pipe", return_value=(parent, child)),
        mock.patch.object(multiprocessing, "Queue", return_value=result_queue),
        mock.patch.object(multiprocessing, "Process", return_value=process),
        mock.patch.object(win32api, "OpenProcess", return_value=handle),
        mock.patch(f"{__name__}._stop_process_by_id") as stop,
        mock.patch(f"{__name__}._cleanup_tracked_excel") as cleanup,
        pytest.raises(pytest.fail.Exception, match="timed out"),
    ):
        _run_issue107_in_child(mock.Mock(), tmp_path)
    stop.assert_called_once_with(456)
    cleanup.assert_called_once_with(345, handle)
    parent.send.assert_called_once_with("registered")


def test_issue107_without_excel_identity_does_not_target_excel(tmp_path: Path) -> None:
    """Without a registered Excel PID, no Excel process is targeted."""
    parent, child = mock.Mock(), mock.Mock()
    parent.poll.return_value = False
    process = mock.Mock()
    process.pid = 456
    process.is_alive.side_effect = [True, False]
    with (
        mock.patch.object(multiprocessing, "Pipe", return_value=(parent, child)),
        mock.patch.object(multiprocessing, "Queue"),
        mock.patch.object(multiprocessing, "Process", return_value=process),
        mock.patch(f"{__name__}._stop_process_by_id") as stop,
        mock.patch(f"{__name__}._cleanup_tracked_excel") as cleanup,
        pytest.raises(pytest.fail.Exception, match="did not identify"),
    ):
        _run_issue107_in_child(mock.Mock(), tmp_path)
    stop.assert_called_once_with(456)
    cleanup.assert_not_called()


def _run_issue107_with_hanging_excel(
    target_path: str, result_queue: multiprocessing.Queue, connection: Connection
) -> None:
    """Keep the test-owned Excel alive until the worker times out."""
    _ = target_path, result_queue
    excel = _tracked_excel_application(
        pre_commit_vba.get_noninteractive_excel_app, connection
    )
    try:
        time.sleep(60)
    finally:
        excel.Quit()


@pytest.mark.skipif(DispatchEx is None, reason="pywin32 is only available on Windows")
@pytest.mark.parametrize("timed_out", [False, True])
def test_issue107_does_not_close_excel_started_during_test(
    tmp_path: Path, *, timed_out: bool
) -> None:
    """A second Excel instance started during the regression test remains available."""
    win32process = pytest.importorskip("win32process")
    fixture = Path(
        "tests",
        "excel",
        "fixtures",
        "issue107",
        "Issue107_Repro_WorkbookOpen_MsgBox.xlsm",
    )
    shutil.copy2(fixture, tmp_path / fixture.name)
    register = _register_test_excel
    unrelated_excel = None

    def register_and_start_unrelated(
        connection: Connection,
        *,
        timeout: float,
    ) -> tuple[int, _WindowsProcessHandle]:
        nonlocal unrelated_excel
        process_id, handle = register(connection, timeout=timeout)
        succeeded = False
        try:
            unrelated_excel = DispatchEx("Excel.Application")
            unrelated_excel.Visible = False
            unrelated_excel.DisplayAlerts = False
            _, unrelated_pid = win32process.GetWindowThreadProcessId(
                unrelated_excel.Hwnd
            )
            if unrelated_pid == process_id:
                msg = "The two Excel applications do not have separate processes"
                raise RuntimeError(msg)
            succeeded = True
            return process_id, handle
        finally:
            if not succeeded:
                _cleanup_tracked_excel(process_id, handle)

    try:
        with mock.patch(
            f"{__name__}._register_test_excel",
            side_effect=register_and_start_unrelated,
        ):
            if timed_out:
                with pytest.raises(pytest.fail.Exception, match="timed out"):
                    _run_issue107_in_child(
                        _run_issue107_with_hanging_excel, tmp_path, timeout=5
                    )
            else:
                exit_code, output = _run_issue107_in_child(
                    _run_check_issue107_with_cli_runner, tmp_path
                )
                assert exit_code == 1, output  # noqa: S101
        assert unrelated_excel is not None  # noqa: S101
        assert unrelated_excel.Version  # noqa: S101
    finally:
        if unrelated_excel is not None:
            unrelated_excel.Quit()


@pytest.mark.parametrize("failure", ["creation", "inspection"])
def test_issue107_cleans_registered_excel_when_unrelated_setup_fails(
    tmp_path: Path, failure: str
) -> None:
    """Unrelated Excel setup failures still clean up the registered process."""
    win32process = pytest.importorskip("win32process")
    handle = mock.Mock()
    unrelated_excel = mock.Mock()
    unrelated_excel.Hwnd = 123
    dispatch = mock.Mock(return_value=unrelated_excel)
    if failure == "creation":
        dispatch.side_effect = RuntimeError("unrelated Excel setup failed")

    def run_child(*_args: object, **_kwargs: object) -> tuple[int, str]:
        _register_test_excel(mock.Mock(), timeout=5)
        return 0, ""

    with (
        mock.patch(f"{__name__}._register_test_excel", return_value=(345, handle)),
        mock.patch(f"{__name__}._run_issue107_in_child", side_effect=run_child),
        mock.patch(f"{__name__}.DispatchEx", dispatch),
        mock.patch.object(
            win32process,
            "GetWindowThreadProcessId",
            side_effect=RuntimeError("unrelated Excel setup failed"),
        ),
        mock.patch.object(shutil, "copy2"),
        mock.patch(f"{__name__}._cleanup_tracked_excel") as cleanup,
        pytest.raises(RuntimeError, match="unrelated Excel setup failed"),
    ):
        test_issue107_does_not_close_excel_started_during_test(
            tmp_path, timed_out=False
        )

    cleanup.assert_called_once_with(345, handle)
    if failure == "inspection":
        unrelated_excel.Quit.assert_called_once_with()


class TestExcelCleanupLogging:
    """Tests for debug logging during Excel cleanup failures."""

    def test_get_workbook_version_logs_cleanup_failures(self, caplog) -> None:  # noqa: ANN001
        """Cleanup failures should be logged without masking version retrieval."""
        caplog.set_level(logging.DEBUG)
        workbook = mock.Mock()
        workbook.BuiltinDocumentProperties.return_value = "0.3.11"
        workbook.Close.side_effect = OSError("close failed")

        excel_app = mock.Mock()
        excel_app.Workbooks.Open.return_value = workbook
        excel_app.Quit.side_effect = OSError("quit failed")

        with mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", return_value=excel_app
        ):
            result = pre_commit_vba.get_office_file_version(Path("dummy.xlsm"))

        assert result == "0.3.11"  # noqa: S101
        assert "Failed to clean up Excel resource: workbook" in caplog.text  # noqa: S101
        assert "Failed to clean up Excel resource: application" in caplog.text  # noqa: S101

    def test_exporter_logs_cleanup_failures(self, tmp_path: Path, caplog) -> None:  # noqa: ANN001
        """Exporter cleanup failures should be traceable at debug level."""
        caplog.set_level(logging.DEBUG)
        workbook = mock.Mock()
        workbook.VBProject.VBComponents = []
        workbook.Close.side_effect = OSError("close failed")

        excel_app = mock.Mock()
        excel_app.Workbooks.Open.return_value = workbook
        excel_app.Quit.side_effect = OSError("quit failed")

        settings = pre_commit_vba.SettingsFoldersHandleOffice(
            pre_commit_vba.SettingsCommonFolder(Path(tmp_path, "dummy.xlsm"), ".VBA"),
            "export",
            "customUI",
            "code",
        )

        with mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", return_value=excel_app
        ):
            pre_commit_vba.ExcelVbaExporter(settings)

        assert "Failed to clean up Excel resource: workbook" in caplog.text  # noqa: S101
        assert "Failed to clean up Excel resource: application" in caplog.text  # noqa: S101

    def test_get_workbook_version_swallows_non_com_cleanup_errors(
        self, caplog: pytest.LogCaptureFixture
    ) -> None:
        """Non-COM cleanup errors should not alter command outcome."""
        caplog.set_level(logging.DEBUG)
        workbook = mock.Mock()
        workbook.BuiltinDocumentProperties.return_value = "0.3.11"
        workbook.Close.side_effect = AttributeError("close failed")

        excel_app = mock.Mock()
        excel_app.Workbooks.Open.return_value = workbook
        excel_app.Quit.side_effect = TypeError("quit failed")

        with mock.patch.object(
            pre_commit_vba, "get_noninteractive_excel_app", return_value=excel_app
        ):
            result = pre_commit_vba.get_office_file_version(Path("dummy.xlsm"))

        assert result == "0.3.11"  # noqa: S101
        assert "Failed to clean up Excel resource: workbook" in caplog.text  # noqa: S101
        assert "Failed to clean up Excel resource: application" in caplog.text  # noqa: S101

    def test_cleanup_logs_com_errors(self, caplog) -> None:  # noqa: ANN001
        """COM cleanup errors should be logged without escaping."""
        caplog.set_level(logging.DEBUG)
        action = mock.Mock(
            side_effect=pre_commit_vba.com_error(-1, "cleanup failed", None)
        )

        pre_commit_vba.cleanup_office_resource(action, "application", "Excel")

        assert "Failed to clean up Excel resource: application" in caplog.text  # noqa: S101


class TestWordCleanupLogging:
    """Tests for debug logging during Word cleanup failures."""

    def test_get_document_version_uses_word_application(self) -> None:
        """Word files should use Documents.Open and document cleanup."""
        document = mock.Mock()
        document.BuiltinDocumentProperties.return_value = "0.3.11"
        word_app = mock.Mock()
        word_app.Documents.Open.return_value = document

        with mock.patch.object(
            pre_commit_vba, "get_noninteractive_word_app", return_value=word_app
        ):
            result = pre_commit_vba.get_office_file_version(Path("dummy.docm"))

        assert result == "0.3.11"  # noqa: S101
        word_app.Documents.Open.assert_called_once_with(
            "dummy.docm", ReadOnly=True, AddToRecentFiles=False
        )
        document.Close.assert_called_once_with(SaveChanges=False)
        word_app.Quit.assert_called_once_with()

    def test_get_presentation_version_uses_powerpoint_application(self) -> None:
        """PowerPoint files should use Presentations.Open and presentation cleanup."""
        presentation = mock.Mock()
        presentation.BuiltinDocumentProperties.return_value = "0.3.11"
        powerpoint_app = mock.Mock()
        powerpoint_app.Presentations.Open.return_value = presentation

        with mock.patch.object(
            pre_commit_vba,
            "get_noninteractive_powerpoint_app",
            return_value=powerpoint_app,
        ):
            result = pre_commit_vba.get_office_file_version(Path("dummy.pptm"))

        assert result == "0.3.11"  # noqa: S101
        powerpoint_app.Presentations.Open.assert_called_once_with(
            "dummy.pptm", ReadOnly=True, WithWindow=False
        )
        presentation.Close.assert_called_once_with()
        powerpoint_app.Quit.assert_called_once_with()

    def test_exporter_logs_cleanup_failures(self, tmp_path: Path, caplog) -> None:  # noqa: ANN001
        """Word exporter cleanup failures should identify Word resources."""
        caplog.set_level(logging.DEBUG)
        document = mock.Mock()
        document.VBProject.VBComponents = []
        document.Close.side_effect = OSError("close failed")

        word_app = mock.Mock()
        word_app.Documents.Open.return_value = document
        word_app.Quit.side_effect = OSError("quit failed")

        settings = pre_commit_vba.SettingsFoldersHandleOffice(
            pre_commit_vba.SettingsCommonFolder(Path(tmp_path, "dummy.docm"), ".VBA"),
            str(tmp_path / "export"),
            "customUI",
            "code",
        )

        with mock.patch.object(
            pre_commit_vba, "get_noninteractive_word_app", return_value=word_app
        ):
            pre_commit_vba.WordVbaExporter(settings)

        assert "Failed to clean up Word resource: document" in caplog.text  # noqa: S101
        assert "Failed to clean up Word resource: application" in caplog.text  # noqa: S101


class TestConfigureLogStreamEncoding:
    """Tests for stderr encoding configuration behavior."""

    def test_non_windows_platform_returns_without_reconfigure(self) -> None:
        """Non-Windows environments should not reconfigure stderr."""
        stderr = mock.Mock()
        stderr.reconfigure = mock.Mock()

        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "linux"),
            mock.patch.object(pre_commit_vba.sys, "stderr", stderr),
        ):
            pre_commit_vba.configure_log_stream_encoding()

        stderr.reconfigure.assert_not_called()

    def test_none_stderr_returns_without_reconfigure(self) -> None:
        """Missing stderr stream should exit without attempting reconfigure."""
        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "win32"),
            mock.patch.object(pre_commit_vba.sys, "stderr", None),
        ):
            pre_commit_vba.configure_log_stream_encoding()

    def test_reconfigure_skipped_for_tty_stderr(self) -> None:
        """Interactive terminals should keep their active code page."""
        stderr = mock.Mock()
        stderr.isatty.return_value = True
        stderr.reconfigure = mock.Mock()

        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "win32"),
            mock.patch.object(pre_commit_vba.sys, "stderr", stderr),
        ):
            pre_commit_vba.configure_log_stream_encoding()

        stderr.reconfigure.assert_not_called()

    def test_non_callable_reconfigure_returns_without_error(self) -> None:
        """Non-callable reconfigure should short-circuit safely."""
        stderr = object()

        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "win32"),
            mock.patch.object(pre_commit_vba.sys, "stderr", stderr),
        ):
            pre_commit_vba.configure_log_stream_encoding()

    def test_reconfigure_value_error_is_swallowed(self) -> None:
        """ValueError from reconfigure should be swallowed."""
        stderr = mock.Mock()
        stderr.isatty.return_value = False
        stderr.reconfigure = mock.Mock(side_effect=ValueError("bad encoding"))

        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "win32"),
            mock.patch.object(pre_commit_vba.sys, "stderr", stderr),
        ):
            pre_commit_vba.configure_log_stream_encoding()

        stderr.reconfigure.assert_called_once_with(encoding="utf-8", errors="replace")

    def test_reconfigure_applied_for_non_tty_stderr(self) -> None:
        """Captured logs should be forced to UTF-8 on Windows."""
        stderr = mock.Mock()
        stderr.isatty.return_value = False
        stderr.reconfigure = mock.Mock()

        with (
            mock.patch.object(pre_commit_vba.sys, "platform", "win32"),
            mock.patch.object(pre_commit_vba.sys, "stderr", stderr),
        ):
            pre_commit_vba.configure_log_stream_encoding()

        stderr.reconfigure.assert_called_once_with(encoding="utf-8", errors="replace")


class TestAddToStaging:
    """Tests for add_to_staging helper."""

    def test_kills_process_when_git_add_times_out(self, tmp_path: Path) -> None:
        """Timeout during git add should trigger process.kill and retry communicate."""
        settings = pre_commit_vba.SettingsFoldersHandleOffice(
            pre_commit_vba.SettingsCommonFolder(tmp_path / "book.xlsm", ".VBA"),
            "export",
            "customUI",
            "code",
        )

        process = mock.Mock()
        process.communicate.side_effect = [
            subprocess.TimeoutExpired(cmd="git add", timeout=15),
            (b"", b""),
        ]
        process.returncode = 0

        with mock.patch.object(
            pre_commit_vba.subprocess, "Popen", return_value=process
        ):
            pre_commit_vba.add_to_staging(settings)

        process.kill.assert_called_once_with()
        assert process.communicate.call_args_list == [  # noqa: S101
            mock.call(timeout=15),
            mock.call(),
        ]


class TestGetStagingStatus:
    """Tests for get_staging_status helper."""

    def test_kills_process_when_write_tree_times_out(self) -> None:
        """Timeout during git write-tree should trigger kill and retry communicate."""
        process = mock.Mock()
        process.communicate.side_effect = [
            subprocess.TimeoutExpired(cmd="git write-tree", timeout=15),
            (b"tree-id\n", b""),
        ]
        process.returncode = 0

        with mock.patch.object(
            pre_commit_vba.subprocess, "Popen", return_value=process
        ):
            result = pre_commit_vba.get_staging_status()

        process.kill.assert_called_once_with()
        assert process.communicate.call_args_list == [  # noqa: S101
            mock.call(timeout=15),
            mock.call(),
        ]
        assert result == "tree-id\n"  # noqa: S101


class TestExtractCommandStagingStatus:
    """Tests for extract command staging-status failure handling."""

    def test_extract_exits_when_post_extract_staging_status_fails(self) -> None:
        """StagingStatusError after extraction should exit with code 1."""
        with (
            mock.patch.object(
                pre_commit_vba,
                "get_staging_status",
                side_effect=["before-tree", pre_commit_vba.StagingStatusError()],
            ) as get_status,
            mock.patch.object(Path, "glob", return_value=[]),
        ):
            result = runner.invoke(app, ["extract", "--target-path", "."])

        assert result.exit_code == 1  # noqa: S101
        assert get_status.call_args_list == [mock.call(), mock.call()]  # noqa: S101


class TestGetCurrentBranchName:
    """Tests for get_current_branch_name helper."""

    def test_kills_process_when_rev_parse_times_out(self) -> None:
        """Timeout during git rev-parse should trigger kill and retry."""
        process = mock.Mock()
        process.communicate.side_effect = [
            subprocess.TimeoutExpired(cmd="git rev-parse", timeout=15),
            (b"feature/test-branch\n", b""),
        ]

        with mock.patch.object(
            pre_commit_vba.subprocess, "Popen", return_value=process
        ):
            result = pre_commit_vba.get_current_branch_name()

        process.kill.assert_called_once_with()
        assert process.communicate.call_args_list == [  # noqa: S101
            mock.call(timeout=15),
            mock.call(),
        ]
        assert result == "feature/test-branch"  # noqa: S101


class TestHasRubberduckAddinReferences:
    """Tests for has_rubberduck_addin_references helper."""

    def test_returns_false_when_workbook_cannot_be_opened(self, tmp_path: Path) -> None:
        """OSError while opening workbook should return False."""
        missing_workbook = Path(tmp_path, "missing.xlsm")

        result = pre_commit_vba.has_rubberduck_addin_references(missing_workbook)

        assert result is False  # noqa: S101


class TestVbaCompressedStreamHelpers:
    """Tests for the VBA compressed-stream helpers."""

    def test_validate_vba_chunk_raises_for_invalid_signature(self) -> None:
        """Invalid compressed-chunk signatures should raise ValueError."""
        with pytest.raises(ValueError, match="Invalid CompressedChunkSignature"):
            pre_commit_vba._validate_vba_chunk(3, chunk_signature=0, chunk_flag=0)  # noqa: SLF001

    def test_validate_vba_chunk_raises_for_raw_chunk_size_mismatch(self) -> None:
        """Raw chunks must use the fixed 4098-byte size."""
        with pytest.raises(ValueError, match="Invalid raw chunk size"):
            pre_commit_vba._validate_vba_chunk(10, chunk_signature=0b011, chunk_flag=0)  # noqa: SLF001

    def test_copy_token_help_uses_expected_masks(self) -> None:
        """Copy-token masks should match the VBA specification."""
        assert pre_commit_vba._copy_token_help(5, 0) == (4095, -4096, 4, 4098)  # noqa: S101, SLF001

    def test_decompress_vba_tokens_handles_copy_token_within_chunk(self) -> None:
        """Copy tokens should append bytes produced in the current chunk."""
        data = bytearray([0, 0, 0b00000010, 0x41, 0x00, 0x00])
        decompressed = bytearray()

        pos = pre_commit_vba._decompress_vba_tokens(data, 0, len(data), decompressed)  # noqa: SLF001

        assert pos == len(data)  # noqa: S101
        assert decompressed == b"A" * 4  # noqa: S101

    def test_decompress_vba_tokens_rejects_copy_token_from_previous_chunk(self) -> None:
        """Copy tokens must not reference bytes from a previous chunk."""
        data = bytearray([0, 0, 0b00000001, 0x00, 0x00])
        decompressed = bytearray(b"ABCD")

        with pytest.raises(ValueError, match="previous chunk"):
            pre_commit_vba._decompress_vba_tokens(  # noqa: SLF001
                data, 0, len(data), decompressed
            )

    def test_decompress_vba_tokens_rejects_truncated_copy_token(self) -> None:
        """A trailing flag bit without a complete token should be rejected.

        The token should be treated as corruption instead of a valid stop.
        """
        data = bytearray([0, 0, 0b00000001, 0x00])
        decompressed = bytearray(b"AB")

        with pytest.raises(
            ValueError, match=r"Truncated.*copy token|copy token.*truncated"
        ):
            pre_commit_vba._decompress_vba_tokens(data, 0, len(data), decompressed)  # noqa: SLF001

    def test_decompress_stream_rejects_invalid_signature(self) -> None:
        """A stream with an invalid signature byte should fail fast."""
        with pytest.raises(ValueError, match="invalid signature byte"):
            pre_commit_vba.decompress_stream(b"")

    def test_decompress_stream_rejects_truncated_chunk_header(self) -> None:
        """A stream ending in a partial chunk header should fail cleanly."""
        with pytest.raises(ValueError, match="Truncated VBA compressed chunk header"):
            pre_commit_vba.decompress_stream(b"\x01\x00")

    def test_decompress_stream_rejects_truncated_raw_chunk(self) -> None:
        """A raw chunk shorter than its declared size should fail cleanly."""
        stream = b"\x01" + struct.pack("<H", 0x3FFF) + b"AB"

        with pytest.raises(ValueError, match="exceeds container"):
            pre_commit_vba.decompress_stream(stream)

    def test_decompress_stream_returns_data_from_raw_chunk(self) -> None:
        """Raw chunks should be copied without token decompression."""
        raw_data = bytes(index % 256 for index in range(4096))
        stream = b"\x01" + struct.pack("<H", 0x3FFF) + raw_data

        assert pre_commit_vba.decompress_stream(stream) == raw_data  # noqa: S101

    def test_check_skips_files_without_vba_code(self, tmp_path: Path) -> None:
        """Check should ignore office files that do not contain VBA code."""
        target_dir = Path(tmp_path, "target")
        target_dir.mkdir()
        (target_dir / "ignore.txt").write_text("hello", encoding="utf-8")

        with (
            mock.patch.object(
                pre_commit_vba,
                "get_version_from_branch_name",
                return_value="0.0.1-alpha",
            ),
            mock.patch.object(pre_commit_vba, "has_vba_code", return_value=False),
            mock.patch.object(pre_commit_vba, "is_office_file", return_value=True),
            pytest.raises(SystemExit) as exc_info,
        ):
            pre_commit_vba.check(target_path=str(target_dir))

        assert exc_info.value.code == 0  # noqa: S101

    def test_check_skips_temporary_office_files(self, tmp_path: Path) -> None:
        """Check should ignore Office lock files."""
        temporary_file = Path(tmp_path, "~$workbook.xlsm")
        temporary_file.write_bytes(b"")

        with (
            mock.patch.object(
                pre_commit_vba,
                "get_version_from_branch_name",
                return_value="0.0.1-alpha",
            ),
            mock.patch.object(pre_commit_vba, "is_office_file") as is_office_file,
            pytest.raises(SystemExit) as exc_info,
        ):
            pre_commit_vba.check(target_path=str(tmp_path))

        assert exc_info.value.code == 0  # noqa: S101
        is_office_file.assert_not_called()


def test_extract_skips_temporary_office_files(tmp_path: Path) -> None:
    """Extract should ignore Office lock files."""
    temporary_file = Path(tmp_path, "~$workbook.xlsm")
    temporary_file.write_bytes(b"")

    with mock.patch.object(pre_commit_vba, "is_office_file") as is_office_file:
        result = runner.invoke(app, ["extract", "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101
    is_office_file.assert_not_called()


def test_extract_skips_office_files_without_vba_code(tmp_path: Path) -> None:
    """Extract should ignore Office files without a VBA project."""
    office_file = Path(tmp_path, "workbook.xlsm")
    office_file.write_bytes(b"")

    with (
        mock.patch.object(pre_commit_vba, "is_office_file", return_value=True),
        mock.patch.object(pre_commit_vba, "has_vba_code", return_value=False),
    ):
        result = runner.invoke(app, ["extract", "--target-path", str(tmp_path)])

    assert result.exit_code == 0, result.output  # noqa: S101


class TestCodeMetadataPortionIsOkInTrailingWhitespaceCheck:
    """Test class for code metadata portion in trailing whitespace check."""

    @pytest.fixture(scope="class")
    @classmethod
    def set_up(cls) -> typing.tuple[subprocess.Popen, bytes]:
        """Set up for test."""
        with mock.patch.object(pre_commit_vba, "add_to_staging", return_value=None):
            test_target_path = Path(
                Path.cwd(), "tests", "excel", "extract", "with_codes", "v0.0.1-alpha"
            )
            runner.invoke(
                app,
                [
                    "extract",
                    "--target-path",
                    test_target_path.as_posix(),
                    "--folder-suffix",
                    ".test",
                    "--export-folder",
                    "export",
                    "--custom-ui-folder",
                    "customUI",
                    "--code-folder",
                    "code",
                    "--enable-folder-annotation",
                    "--create-gitignore",
                ],
            )
        process = subprocess.Popen(  # noqa: S603
            [  # noqa: S607
                "prek",
                "run",
                "trailing-whitespace",
                "--files",
                Path(
                    test_target_path,
                    "test.xlsm.test",
                    "code",
                    "registerForm",
                    "RegisterProductForm.frm",
                ).as_posix(),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        try:
            stdout_data, _ = process.communicate(timeout=15)
        except subprocess.TimeoutExpired:
            process.kill()
            stdout_data, _ = process.communicate()
        finally:
            shutil.rmtree(Path(test_target_path, "test.xlsm.test"), ignore_errors=True)
            shutil.rmtree(Path(test_target_path, "test.xltm.test"), ignore_errors=True)
            shutil.rmtree(Path(test_target_path, "test.xlam.test"), ignore_errors=True)
        return process, stdout_data

    def test_process_return_code_is_zero(
        self,
        set_up: typing.tuple[subprocess.Popen, bytes],
    ) -> None:
        """Test that the process return code is zero."""
        process, _ = set_up
        assert process.returncode == 0  # noqa: S101

    def test_stdout_contains_passed_message(
        self,
        set_up: typing.tuple[subprocess.Popen, bytes],
    ) -> None:
        """Test that the stdout contains 'Passed' message."""
        _, stdout_data = set_up
        pattern = r"trim trailing whitespace.*Passed"
        assert re.search(pattern, stdout_data.decode("utf-8")) is not None  # noqa: S101


class TestExtractCommandPositiveOptions:
    """Test class for extract command."""

    def extract_command_fixture(
        self, caplog: pytest.LogCaptureFixture, target_path: Path
    ) -> Result:
        """Test that the extract command executes without errors."""
        caplog.set_level(DEBUG)
        return runner.invoke(
            app,
            [
                "extract",
                "--target-path",
                str(target_path),
                "--folder-suffix",
                ".test",
                "--export-folder",
                "export",
                "--custom-ui-folder",
                "customUI",
                "--code-folder",
                "code",
                "--enable-folder-annotation",
                "--create-gitignore",
            ],
        )

    def test_target_path_is_logged(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that target_path is logged."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert str(tmp_path.resolve()).lower() in caplog.text  # noqa: S101

    def test_folder_suffix_is_test(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that folder suffix is '.test'."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "folder-suffix: .test" in caplog.text  # noqa: S101

    def test_export_folder_is_export(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that export folder is 'export'."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "export-folder: export" in caplog.text  # noqa: S101

    def test_custom_ui_folder_is_custom_ui(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that custom ui folder is 'customUI'."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "custom-ui-folder: customUI" in caplog.text  # noqa: S101

    def test_code_folder_is_code(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that code folder is 'code'."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "code-folder: code" in caplog.text  # noqa: S101

    def test_enable_folder_annotation_is_true(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that enable-folder-annotation is True."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "enable-folder-annotation: True" in caplog.text  # noqa: S101

    def test_create_gitignore_is_true(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that create-gitignore is True."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "create-gitignore: True" in caplog.text  # noqa: S101


@pytest.mark.skipif(DispatchEx is None, reason="pywin32 is only available on Windows")
class TestExtractCommandExistenceFiles:
    """Test class for extract command."""

    extract_folder = Path(
        Path.cwd(), "tests", "excel", "extract", "with_codes", "v0.0.1-alpha"
    )

    @pytest.fixture(scope="class")
    @classmethod
    def prepare_pre_existing_excel(
        cls,
    ) -> typing.tuple[pre_commit_vba.ExcelApplicationProtocol, CliRunner]:
        """Fixture to prepare pre-existing Excel workbook for testing."""
        extract_folder = Path(
            Path.cwd(), "tests", "excel", "extract", "with_codes", "v0.0.1-alpha"
        )
        generated_folder = Path(extract_folder, "test.xlsm.test")
        _excel_instance = DispatchEx("Excel.Application")
        _excel_instance.Visible = False
        _excel_instance.DisplayAlerts = False
        _workbook = _excel_instance.Workbooks.Open(
            Path(extract_folder, "test.xlsm").as_posix(), ReadOnly=True
        )
        try:
            sut = cls.sut()
            yield _excel_instance, sut
        finally:
            _workbook.Close(SaveChanges=False)
            _excel_instance.Quit()
            shutil.rmtree(generated_folder, ignore_errors=True)
            shutil.rmtree(Path(extract_folder, "test.xltm.test"), ignore_errors=True)
            shutil.rmtree(Path(extract_folder, "test.xlam.test"), ignore_errors=True)

    @classmethod
    def sut(cls) -> CliRunner:
        """Fixture for TestExtractCommandExistenceFiles."""
        with mock.patch.object(pre_commit_vba, "add_to_staging", return_value=None):
            return runner.invoke(
                app,
                [
                    "extract",
                    "--target-path",
                    "tests/excel/extract/with_codes/v0.0.1-alpha",
                    "--folder-suffix",
                    ".test",
                    "--export-folder",
                    "export",
                    "--custom-ui-folder",
                    "customUI",
                    "--code-folder",
                    "code",
                    "--enable-folder-annotation",
                    "--create-gitignore",
                ],
            )

    @pytest.mark.parametrize(
        "file",
        [
            f"{Path('.gitignore')}",
            f"{Path('export', 'Sheet1.cls')}",
            f"{Path('export', 'ThisWorkbook.cls')}",
            f"{Path('export', 'CustomUI.bas')}",
            f"{Path('export', 'SampleTab.bas')}",
            f"{Path('export', 'upperFolderQuotation.bas')}",
            f"{Path('export', 'upperFolderParentheses.bas')}",
            f"{Path('export', 'lowerFolderParentheses.bas')}",
            f"{Path('export', 'lowerFolderQuotation.bas')}",
            f"{Path('customUI', 'customUI14.xml')}",
            f"{Path('code', 'excel document modules', 'ブック', 'ThisWorkbook.cls')}",
            f"{Path('code', 'excel document modules', 'シート', 'Sheet1.cls')}",
            f"{Path('code', 'customUI', 'CustomUI.bas')}",
            f"{Path('code', 'customUI', 'sample_tab', 'SampleTab.bas')}",
            f"{Path('code', 'folder_annotation', 'upper', 'upperFolderQuotation.bas')}",
            f"{
                Path('code', 'folder_annotation', 'upper', 'upperFolderParentheses.bas')
            }",
            f"{
                Path('code', 'folder_annotation', 'lower', 'lowerFolderParentheses.bas')
            }",
            f"{Path('code', 'folder_annotation', 'lower', 'lowerFolderQuotation.bas')}",
            f"{Path('code', 'Tests', 'TestController.cls')}",
            f"{Path('code', 'Tests', 'domain', 'model', 'TestProductCodeModule.bas')}",
            f"{Path('code', 'domain', 'ErrorCode.cls')}",
            f"{Path('code', 'domain', 'ValidationResult.cls')}",
            f"{Path('code', 'domain', 'model', 'Product.cls')}",
            f"{Path('code', 'domain', 'model', 'ProductCode.cls')}",
            f"{Path('code', 'domain', 'model', 'ProductName.cls')}",
            f"{Path('code', 'registerForm', 'RegisterProductForm.frm')}",
            f"{Path('code', 'registerForm', 'ShowFormModule.bas')}",
            f"{Path('code', 'registerForm', 'IForm.cls')}",
        ],
    )
    def test_exists_file(
        self,
        prepare_pre_existing_excel: typing.tuple[  # noqa: ARG002
            pre_commit_vba.ExcelApplicationProtocol, CliRunner
        ],
        file: str,
    ) -> None:
        """Test that the extract command creates expected files and folders."""
        assert Path(  # noqa: S101
            self.extract_folder, "test.xlsm.test", file
        ).exists()

    def test_terminate_normal(
        self,
        prepare_pre_existing_excel: typing.tuple[
            pre_commit_vba.ExcelApplicationProtocol, CliRunner
        ],
    ) -> None:
        """Test that the extract command terminates normally."""
        _, sut = prepare_pre_existing_excel
        assert sut.exit_code == 0  # noqa: S101

    def test_exists_pre_existing_excel_instance(
        self,
        prepare_pre_existing_excel: typing.tuple[
            pre_commit_vba.ExcelApplicationProtocol, CliRunner
        ],
    ) -> None:
        """Test that the pre-existing Excel instance is not None."""
        excel_instance, _ = prepare_pre_existing_excel
        assert excel_instance is not None  # noqa: S101


def test_not_exists_test1_vba_folder() -> None:
    """Test that the test1.test folder does not exist."""
    test_execute_path = Path(Path.cwd(), "tests", "excel", "without_code")
    if Path(test_execute_path, "test1.test").exists():
        shutil.rmtree(Path(test_execute_path, "test1.test"))
    if Path(test_execute_path, "test_without_codes.xlsm.test").exists():
        shutil.rmtree(Path(test_execute_path, "test_without_codes.xlsm.test"))
    try:
        with mock.patch.object(pre_commit_vba, "add_to_staging", return_value=None):
            runner.invoke(
                app,
                [
                    "extract",
                    "--target-path",
                    "tests/excel/without_code",
                    "--folder-suffix",
                    ".test",
                    "--export-folder",
                    "export",
                    "--custom-ui-folder",
                    "customUI",
                    "--code-folder",
                    "code",
                    "--enable-folder-annotation",
                    "--create-gitignore",
                ],
            )
        test_result = not Path(test_execute_path, "test1.test").exists()
        if Path(test_execute_path, "test1.test").exists():
            shutil.rmtree(Path(test_execute_path, "test1.test"))
        assert test_result  # noqa: S101
    finally:
        shutil.rmtree(
            Path(Path.cwd(), "tests", "excel", "without_code", "test1.test"),
            ignore_errors=True,
        )
        shutil.rmtree(
            Path(test_execute_path, "test_without_codes.xlsm.test"), ignore_errors=True
        )


def test_not_exists_test_without_codes_xlsm_vba_folder() -> None:
    """Test that the test_without_codes.xlsm.test folder does not exist."""
    test_execute_path = Path(Path.cwd(), "tests", "excel", "without_code")
    if Path(test_execute_path, "test1.test").exists():
        shutil.rmtree(Path(test_execute_path, "test1.test"))
    if Path(test_execute_path, "test_without_codes.xlsm.test").exists():
        shutil.rmtree(Path(test_execute_path, "test_without_codes.xlsm.test"))
    xlsm_test_folder_path = Path(test_execute_path, "test_without_codes.xlsm.test")
    if xlsm_test_folder_path.exists():
        shutil.rmtree(xlsm_test_folder_path)
    try:
        with mock.patch.object(pre_commit_vba, "add_to_staging", return_value=None):
            result = runner.invoke(
                app,
                [
                    "extract",
                    "--target-path",
                    test_execute_path.as_posix(),
                    "--folder-suffix",
                    ".test",
                    "--export-folder",
                    "export",
                    "--custom-ui-folder",
                    "customUI",
                    "--code-folder",
                    "code",
                    "--enable-folder-annotation",
                    "--create-gitignore",
                ],
            )
            assert result.exit_code == 0, result.output  # noqa: S101
        test_result = not xlsm_test_folder_path.exists()
        if xlsm_test_folder_path.exists():
            shutil.rmtree(xlsm_test_folder_path)
        assert test_result  # noqa: S101
    finally:
        shutil.rmtree(xlsm_test_folder_path, ignore_errors=True)
        shutil.rmtree(Path(test_execute_path, "test1.test"), ignore_errors=True)


def test_not_exists_test_without_codes_docm_vba_folder() -> None:
    """Test that the test_without_codes.docm.test folder does not exist."""
    test_execute_path = Path(Path.cwd(), "tests", "word", "without_codes")
    docm_test_folder_path = Path(test_execute_path, "test_without_codes.docm.test")
    if docm_test_folder_path.exists():
        shutil.rmtree(docm_test_folder_path)
    try:
        with mock.patch.object(pre_commit_vba, "add_to_staging", return_value=None):
            result = runner.invoke(
                app,
                [
                    "extract",
                    "--target-path",
                    test_execute_path.as_posix(),
                    "--folder-suffix",
                    ".test",
                    "--export-folder",
                    "export",
                    "--custom-ui-folder",
                    "customUI",
                    "--code-folder",
                    "code",
                    "--enable-folder-annotation",
                    "--create-gitignore",
                ],
            )
            assert result.exit_code == 0, result.output  # noqa: S101
        test_result = not docm_test_folder_path.exists()
        if docm_test_folder_path.exists():
            shutil.rmtree(docm_test_folder_path)
        assert test_result  # noqa: S101
    finally:
        shutil.rmtree(docm_test_folder_path, ignore_errors=True)


def test_extract_command_does_not_timeout_on_issue107_repro_workbook() -> None:
    """Issue107: extract command should not block on Workbook_Open macro."""
    repro_workbook = Path(
        Path.cwd(),
        "tests",
        "excel",
        "fixtures",
        "issue107",
        "Issue107_Repro_WorkbookOpen_MsgBox.xlsm",
    )
    assert repro_workbook.exists()  # noqa: S101

    temp_root = Path(tempfile.mkdtemp(prefix="issue107-", dir=Path.cwd() / "tests"))
    target_workbook = Path(temp_root, repro_workbook.name)
    extracted_this_workbook = Path(
        temp_root, f"{repro_workbook.name}.VBA", "export", "ThisWorkbook.cls"
    )
    git_path = shutil.which("git")
    assert git_path is not None  # noqa: S101
    try:
        shutil.copy2(repro_workbook, target_workbook)
        exit_code, output = _run_issue107_in_child(
            _run_extract_issue107_with_cli_runner, temp_root
        )
        assert exit_code == 0, output  # noqa: S101
        assert extracted_this_workbook.is_file()  # noqa: S101
    finally:
        relative_temp_root = temp_root.relative_to(Path.cwd())
        subprocess.run(  # noqa: S603
            [git_path, "reset", "--quiet", "HEAD", "--", str(relative_temp_root)],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            cwd=Path.cwd(),
        )
        shutil.rmtree(temp_root, ignore_errors=True)


def test_check_command_does_not_timeout_on_issue107_repro_workbook() -> None:
    """Issue107: check command should not block on Workbook_Open macro."""
    repro_workbook = Path(
        Path.cwd(),
        "tests",
        "excel",
        "fixtures",
        "issue107",
        "Issue107_Repro_WorkbookOpen_MsgBox.xlsm",
    )
    assert repro_workbook.exists()  # noqa: S101

    temp_root = Path(
        tempfile.mkdtemp(prefix="issue107-check-", dir=Path.cwd() / "tests"),
    )
    target_workbook = Path(temp_root, repro_workbook.name)
    git_path = shutil.which("git")
    assert git_path is not None  # noqa: S101
    try:
        shutil.copy2(repro_workbook, target_workbook)
        exit_code, output = _run_issue107_in_child(
            _run_check_issue107_with_cli_runner, temp_root
        )
        assert exit_code == 1, output  # noqa: S101
    finally:
        relative_temp_root = temp_root.relative_to(Path.cwd())
        subprocess.run(  # noqa: S603
            [git_path, "reset", "--quiet", "HEAD", "--", str(relative_temp_root)],
            check=False,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            cwd=Path.cwd(),
        )
        shutil.rmtree(temp_root, ignore_errors=True)


class TestExtractCommandNegativeOptions:
    """Test class for extract command."""

    def extract_command_fixture(
        self, caplog: pytest.LogCaptureFixture, target_path: Path
    ) -> Result:
        """Test that the extract command executes without errors."""
        caplog.set_level(DEBUG)
        return runner.invoke(
            app,
            [
                "extract",
                "--target-path",
                str(target_path),
                "--folder-suffix",
                ".test",
                "--export-folder",
                "export",
                "--custom-ui-folder",
                "customUI",
                "--code-folder",
                "code",
                "--disable-folder-annotation",
                "--not-create-gitignore",
            ],
        )

    def test_enable_folder_annotation_is_false(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that enable-folder-annotation is False."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "enable-folder-annotation: False" in caplog.text  # noqa: S101

    def test_create_gitignore_is_false(
        self, caplog: pytest.LogCaptureFixture, tmp_path: Path
    ) -> None:
        """Test that create-gitignore is False."""
        result = self.extract_command_fixture(caplog, tmp_path)
        assert result.exit_code == 0  # noqa: S101
        assert "create-gitignore: False" in caplog.text  # noqa: S101


def test_runtime_version_matches_pyproject() -> None:
    """Test that the runtime version matches pyproject.toml."""
    assert pre_commit_vba.__version__ == _project_version()  # noqa: S101


@pytest.mark.parametrize("subcommand", ["extract", "check"])
def test_display_version_subcommand(subcommand: str) -> None:
    """Test that the version is displayed correctly."""
    result = runner.invoke(app, [subcommand, "--version"])
    assert result.exit_code == 0  # noqa: S101
    text = result.output.rstrip()
    pattern = r"pre-commit-vba version: (.*)"
    match = re.search(pattern, text)
    assert match is not None, "Version string not found in output"  # noqa: S101
    assert match.group(1) == pre_commit_vba.__version__  # noqa: S101
    sem_ver_pattern = (
        r"^(?P<major>0|[1-9]\d*)\.(?P<minor>0|[1-9]\d*)"
        r"\.(?P<patch>0|[1-9]\d*)"
        r"(?:-(?P<prerelease>(?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*)"
        r"(?:\.(?:0|[1-9]\d*|\d*[a-zA-Z-][0-9a-zA-Z-]*))*))"
        r"?(?:\+(?P<buildmetadata>[0-9a-zA-Z-]+(?:\.[0-9a-zA-Z-]+)*))?$"
    )
    assert re.match(sem_ver_pattern, match.group(1)) is not None, (  # noqa: S101
        "Version string is not in semantic versioning format"
    )


@pytest.mark.skipif(DispatchEx is None, reason="pywin32 is only available on Windows")
class TestCheckSubCommand:
    """Tests for check sub command."""

    test_target_path = Path("tests", "excel", "extract", "with_codes", "v0.0.1-alpha")

    def test_not_exist_office_files_outs_no_found(
        self, caplog: Generator[pytest.LogCaptureFixture]
    ) -> None:
        """Test not exist workbook in target path."""
        caplog.set_level(logging.INFO)
        with mock.patch.object(
            pre_commit_vba,
            "get_current_branch_name",
            return_value="release/v0.0.1-alpha",
        ):
            sut = runner.invoke(app, ["check"])
            assert sut.exit_code == 0  # noqa: S101
            assert (  # noqa: S101
                "No Office files found in the target path." in caplog.text
            )

    def test_not_a_release_or_hotfix_branch_outs_in_feature_branch(
        self,
        caplog: Generator[pytest.LogCaptureFixture],
    ) -> None:
        """Test not release branch."""
        caplog.set_level(logging.INFO)
        with mock.patch.object(
            pre_commit_vba, "get_current_branch_name", return_value="feature/issue-1234"
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 0  # noqa: S101
            assert "Branch is not a release or hotfix branch" in caplog.text  # noqa: S101

    def test_branch_release_v_0_0_1_0123_outs_invalid_semantic_version(
        self,
        caplog: Generator[pytest.LogCaptureFixture],
    ) -> None:
        """Test invalid semantic version in branch name."""
        caplog.set_level(logging.INFO)
        with mock.patch.object(
            pre_commit_vba,
            "get_current_branch_name",
            return_value="release/v0.0.1-0123",
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 1  # noqa: S101
            assert "Invalid semantic version in branch name" in caplog.text  # noqa: S101

    def test_branch_release_v_0_0_1_alpha_outs_version_check_passed(
        self,
        caplog: Generator[pytest.LogCaptureFixture],
    ) -> None:
        """Test check ok."""
        caplog.set_level(logging.INFO)
        with (
            mock.patch.object(
                pre_commit_vba,
                "get_current_branch_name",
                return_value="release/v0.0.1-alpha",
            ),
            mock.patch.object(
                pre_commit_vba, "has_rubberduck_addin_references", return_value=False
            ),
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 0  # noqa: S101
            assert "Version check passed." in caplog.text  # noqa: S101

    def test_branch_release_v_0_0_1_alpha_outs_version_check_passed_with_temp_xl_file(
        self, caplog: Generator[pytest.LogCaptureFixture]
    ) -> None:
        """Test check ok under the presence of temporary Excel files."""
        caplog.set_level(logging.INFO)
        with (
            mock.patch.object(
                pre_commit_vba,
                "get_current_branch_name",
                return_value="release/v0.0.1-alpha",
            ),
            mock.patch.object(
                pre_commit_vba, "has_rubberduck_addin_references", return_value=False
            ),
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 0  # noqa: S101
            assert "Version check passed." in caplog.text  # noqa: S101

    def test_branch_release_version_mismatch_exits_with_error(
        self, caplog: Generator[pytest.LogCaptureFixture]
    ) -> None:
        """Version mismatch between workbook and branch should exit with error."""
        caplog.set_level(logging.INFO)
        with (
            mock.patch.object(
                pre_commit_vba,
                "get_current_branch_name",
                return_value="release/v0.0.1-alpha",
            ),
            mock.patch.object(
                pre_commit_vba, "has_rubberduck_addin_references", return_value=False
            ),
            mock.patch.object(
                pre_commit_vba, "get_office_file_version", return_value="v9.9.9"
            ),
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 1  # noqa: S101
            assert "Version mismatch" in caplog.text  # noqa: S101

    def test_branch_hotfix_v_0_0_1_alpha_outs_version_check_passed(
        self,
        caplog: Generator[pytest.LogCaptureFixture],
    ) -> None:
        """Test check ok."""
        caplog.set_level(logging.INFO)
        with (
            mock.patch.object(
                pre_commit_vba,
                "get_current_branch_name",
                return_value="hotfix/v0.0.1-alpha",
            ),
            mock.patch.object(
                pre_commit_vba, "has_rubberduck_addin_references", return_value=False
            ),
        ):
            sut = runner.invoke(
                app, ["check", "--target-path", self.test_target_path.as_posix()]
            )
            assert sut.exit_code == 0  # noqa: S101
            assert "Version check passed." in caplog.text  # noqa: S101
