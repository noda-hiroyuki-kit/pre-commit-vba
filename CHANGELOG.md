# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.4.20] - 2027-01-01

### Changed

- Reduce repeated ZIP opens during Custom UI extraction and VBA reference checks. ([#264])  
  Custom UI の抽出と VBA 参照の確認で ZIP を繰り返し開く回数を削減.
- Reuse Office applications when processing multiple files to speed up `extract` and `check`. ([#260])  
  複数ファイルの処理時に Office アプリケーションを再利用し, `extract` と `check` を高速化.
- Update the Excel regression tests to clean up only the Excel instance started by each test, avoiding termination of unrelated Excel processes. ([#262])  
  Excel の回帰テストで各テストが起動した Excel インスタンスのみを終了し、無関係な Excel プロセスの終了を防止.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20261217 to 6.0.12.20261220.  
  `types-pyyaml` の最小要件を 6.0.12.20261217 から 6.0.12.20261220 へ引き上げ.

## [0.4.19] - 2026-12-30

### Changed

- Update the `prek` badge in the English and Japanese documentation.  
  英語版と日本語版のドキュメントで `prek` バッジを更新.
- Raise the minimum `typer` requirement from 0.29.4 to 0.29.5.  
  `typer` の最小要件を 0.29.4 から 0.29.5 へ引き上げ.
- Bump minimum `tox` requirement from 4.70.0 to 4.71.1.  
  `tox` の最小要件を 4.70.0 から 4.71.1 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.40.0 to 1.40.1.  
  `tox-uv` の最小要件を 1.40.0 から 1.40.1 へ引き上げ.

## [0.4.18] - 2026-12-28

### Changed

- Use the latest `cspell-cli` and `yamllint` releases in the documentation's `prek.toml` examples when building the docs. Set `GH_TOKEN` or `GITHUB_TOKEN` to authenticate GitHub API requests and reduce rate-limit issues.  
  ドキュメントのビルド時に `prek.toml` のサンプルで最新の `cspell-cli` と `yamllint` のリリースを使用. `GH_TOKEN` または `GITHUB_TOKEN` を設定すると GitHub API の認証を使用し, レート制限の問題を軽減.
- Raise the minimum `typer` requirement from 0.29.3 to 0.29.4.  
  `typer` の最小要件を 0.29.3 から 0.29.4 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.13.15 to 0.14.0.  
  `uv_build` の最小要件を 0.13.15 から 0.14.0 へ引き上げ.
- Bump minimum `ruff` requirement from 0.17.7 to 0.17.8.  
  `ruff` の最小要件を 0.17.7 から 0.17.8 へ引き上げ.
- Bump minimum `tox` requirement from 4.69.1 to 4.70.0.  
  `tox` の最小要件を 4.69.1 から 4.70.0 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.39.3 to 1.40.0.  
  `tox-uv` の最小要件を 1.39.3 から 1.40.0 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20261206 to 6.0.12.20261217.  
  `types-pyyaml` の最小要件を 6.0.12.20261206 から 6.0.12.20261217 へ引き上げ.
- Bump minimum `ty` requirement from 1.4.0 to 1.5.0.  
  `ty` の最小要件を 1.4.0 から 1.5.0 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.6 to 0.1.7.  
  `zensical` の最小要件を 0.1.6 から 0.1.7 へ引き上げ.
- Update `actions/upload-pages-artifact` from 5.0.0 to 5.0.1.  
  `actions/upload-pages-artifact` を 5.0.0 から 5.0.1 へ更新.

## [0.4.17] - 2026-12-25

### Changed

- Raise the minimum `uv_build` requirement from 0.13.13 to 0.13.15.  
  `uv_build` の最小要件を 0.13.13 から 0.13.15 へ引き上げ.
- Bump minimum `pyyaml` requirement from 6.0.4 to 6.0.5. ([#253])  
  `pyyaml` の最小要件を 6.0.4 から 6.0.5 へ引き上げ.
- Bump minimum `ruff` requirement from 0.17.6 to 0.17.7. ([#253])  
  `ruff` の最小要件を 0.17.6 から 0.17.7 へ引き上げ.
- Bump minimum `tox` requirement from 4.68.3 to 4.69.1. ([#253])  
  `tox` の最小要件を 4.68.3 から 4.69.1 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.38.0 to 1.39.3. ([#253])  
  `tox-uv` の最小要件を 1.38.0 から 1.39.3 へ引き上げ.
- Bump minimum `ty` requirement from 1.3.0 to 1.4.0. ([#253])  
  `ty` の最小要件を 1.3.0 から 1.4.0 へ引き上げ.
- Update the `cspell-cli` hook from 10.5.0 to 10.7.0. ([#253])  
  `cspell-cli` hook を 10.5.0 から 10.7.0 へ更新.

## [0.4.16] - 2026-12-20

### Changed

- Raise the minimum `uv_build` requirement from 0.13.12 to 0.13.13.  
  `uv_build` の最小要件を 0.13.12 から 0.13.13 へ引き上げ.
- Bump minimum `pytest` requirement from 9.1.1 to 9.2.0.  
  `pytest` の最小要件を 9.1.1 から 9.2.0 へ引き上げ.
- Bump minimum `python-slugify` requirement from 9.1.3 to 9.2.1.  
  `python-slugify` の最小要件を 9.1.3 から 9.2.1 へ引き上げ.
- Bump minimum `tox` requirement from 4.67.19 to 4.68.3.  
  `tox` の最小要件を 4.67.19 から 4.68.3 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.37.10 to 1.38.0.  
  `tox-uv` の最小要件を 1.37.10 から 1.38.0 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.5 to 0.1.6.  
  `zensical` の最小要件を 0.1.5 から 0.1.6 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20261122 to 6.0.12.20261206.  
  `types-pyyaml` の最小要件を 6.0.12.20261122 から 6.0.12.20261206 へ引き上げ.
- Update the `ty` hook from 1.1.0 to 1.3.0 and bump the minimum requirement from 1.1.0 to 1.3.0.  
  `ty` hook を 1.1.0 から 1.3.0 へ更新し、最小要件を 1.1.0 から 1.3.0 へ引き上げ.

## [0.4.15] - 2026-12-13

### Changed

- Update README examples to the 0.4.15 release version, completing the README update omitted in 0.4.14.  
  README のサンプルを 0.4.15 リリースバージョンへ更新し、0.4.14で未実施だった更新を完了.
- Bump minimum `ty` requirement from 1.0.0 to 1.1.0.  
  `ty` の最小要件を 1.0.0 から 1.1.0 へ引き上げ.

## [0.4.14] - 2026-12-13

### Changed

- Raise the minimum `uv_build` requirement from 0.13.10 to 0.13.12.  
  `uv_build` の最小要件を 0.13.10 から 0.13.12 へ引き上げ.  
- Configure Dependabot to combine dependency updates across `uv`, `pre-commit`, and GitHub Actions into a single pull request.  
  `uv`、`pre-commit`、GitHub Actions の依存関係更新を Dependabot の 1 つのプルリクエストにまとめるよう設定.
- Replace the scheduled `pre-commit-autoupdate.yml` workflow with Dependabot updates for all versioned pre-commit hooks.  
  バージョン固定された pre-commit hook の更新を Dependabot に一本化し、`pre-commit-autoupdate.yml` ワークフローを削除.
- Bump minimum `tox` requirement from 4.67.16 to 4.67.17. ([#243])  
  `tox` の最小要件を 4.67.16 から 4.67.17 へ引き上げ.
- Bump minimum `tox` requirement from 4.67.17 to 4.67.19. ([#247])  
  `tox` の最小要件を 4.67.17 から 4.67.19 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.37.9 to 1.37.10. ([#243])  
  `tox-uv` の最小要件を 1.37.9 から 1.37.10 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.3 to 0.1.4. ([#243])  
  `zensical` の最小要件を 0.1.3 から 0.1.4 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.4 to 0.1.5. ([#247])  
  `zensical` の最小要件を 0.1.4 から 0.1.5 へ引き上げ.
- Bump minimum `ty` requirement from 0.0.111 to 0.0.115. ([#243])  
  `ty` の最小要件を 0.0.111 から 0.0.115 へ引き上げ.
- Bump minimum `ty` requirement from 0.0.115 to 1.0.0. ([#247])  
  `ty` の最小要件を 0.0.115 から 1.0.0 へ引き上げ.
- Update `astral-sh/setup-uv` from 10.4.1 to 10.4.2. ([#245])  
  `astral-sh/setup-uv` を 10.4.1 から 10.4.2 へ更新.

## [0.4.13] - 2026-12-06

### Changed

- Raise the minimum `typer` requirement from 0.29.2 to 0.29.3.  
  `typer` の最小要件を 0.29.2 から 0.29.3 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.13.9 to 0.13.10.  
  `uv_build` の最小要件を 0.13.9 から 0.13.10 へ引き上げ.  
- Update the `zizmor` hook from 1.32.0 to 1.33.1. ([#238])  
  `zizmor` hook を 1.32.0 から 1.33.1 へ更新.
- Update the `ty` hook from 0.0.107 to 0.0.109. ([#238])  
  `ty` hook を 0.0.107 から 0.0.109 へ更新.
- Bump minimum `pyyaml` requirement from 6.0.3 to 6.0.4. ([#239])  
  `pyyaml` の最小要件を 6.0.3 から 6.0.4 へ引き上げ.
- Bump minimum `tox` requirement from 4.67.15 to 4.67.16. ([#239])  
  `tox` の最小要件を 4.67.15 から 4.67.16 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.2 to 0.1.3. ([#239])  
  `zensical` の最小要件を 0.1.2 から 0.1.3 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20261113 to 6.0.12.20261122. ([#239])  
  `types-pyyaml` の最小要件を 6.0.12.20261113 から 6.0.12.20261122 へ引き上げ.
- Bump the minimum `ty` requirement from 0.0.107 to 0.0.109. ([#239])  
  `ty` の最小要件を 0.0.107 から 0.0.109 へ引き上げ.
- Bump the minimum `ty` requirement from 0.0.109 to 0.0.111.  
  `ty` の最小要件を 0.0.109 から 0.0.111 へ引き上げ.
- Update the `cspell-cli` hook from 10.4.1 to 10.5.0.
  `cspell-cli` hook を 10.4.1 から 10.5.0 へ更新.

## [0.4.12] - 2026-11-30

### Changed

- Raise the minimum `typer` requirement from 0.29.0 to 0.29.2.  
  `typer` の最小要件を 0.29.0 から 0.29.2 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.13.7 to 0.13.9.  
  `uv_build` の最小要件を 0.13.7 から 0.13.9 へ引き上げ.  
- Bump minimum `ruff` requirement from 0.17.4 to 0.17.6.  
  `ruff` の最小要件を 0.17.4 から 0.17.6 へ引き上げ.
- Bump minimum `tox` requirement from 4.67.13 to 4.67.15.  
  `tox` の最小要件を 4.67.13 から 4.67.15 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.37.7 to 1.37.9.  
  `tox-uv` の最小要件を 1.37.7 から 1.37.9 へ引き上げ.
- Bump minimum `zensical` requirement from 0.1.1 to 0.1.2.  
  `zensical` の最小要件を 0.1.1 から 0.1.2 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20261103 to 6.0.12.20261113.  
  `types-pyyaml` の最小要件を 6.0.12.20261103 から 6.0.12.20261113 へ引き上げ.
- Bump the minimum `ty` requirement from 0.0.100 to 0.0.107.  
  `ty` の最小要件を 0.0.100 から 0.0.107 へ引き上げ.
- Update `j178/prek-action` from 3.1.0 to 3.1.1.  
  `j178/prek-action` を 3.1.0 から 3.1.1 へ更新.
- Update the cspell hook from 10.4.0 to 10.4.1.  
  cspell hook を 10.4.0 から 10.4.1 へ更新.
- Update `astral-sh/setup-uv` from 10.3.3 to 10.4.0. ([#237])  
  `astral-sh/setup-uv` を 10.3.3 から 10.4.0 へ更新.

## [0.4.11] - 2026-11-22

### Changed

- Update `j178/prek-action` from 3.0.1 to 3.1.0.  
  `j178/prek-action` を 3.0.1 から 3.1.0 へ更新.
- Update `actions/setup-python` from 7.0.0 to 7.1.0.  
  `actions/setup-python` を 7.0.0 から 7.1.0 へ更新.
- Update `astral-sh/setup-uv` from 10.3.0 to 10.3.3.  
  `astral-sh/setup-uv` を 10.3.0 から 10.3.3 へ更新.
- Update `peter-evans/create-pull-request` from 8.1.1 to 8.1.3.  
  `peter-evans/create-pull-request` を 8.1.1 から 8.1.3 へ更新.
- Update the `zizmor` hook from 1.31.1 to 1.32.0.  
  `zizmor` hook を 1.31.1 から 1.32.0 へ更新.
- Update the `uv` version used by the documentation workflow from 0.13.6 to 0.13.7.  
  ドキュメントワークフローで使用する `uv` のバージョンを 0.13.6 から 0.13.7 へ更新.
- Use the latest `uv` version in mise.  
  mise で最新の `uv` を使用.
- Increase `uv`'s `exclude-newer` delay from 8 days to 10 days.  
  `uv` の `exclude-newer` の遅延期間を 8 日から 10 日へ延長.
- Raise the minimum `uv_build` requirement from 0.13.6 to 0.13.7.  
  `uv_build` の最小要件を 0.13.6 から 0.13.7 へ引き上げ.
- Bump minimum `pytest-randomly` requirement from 5.0.0 to 5.1.0.  
  `pytest-randomly` の最小要件を 5.0.0 から 5.1.0 へ引き上げ.
- Bump minimum `ruff` requirement from 0.17.3 to 0.17.4.  
  `ruff` の最小要件を 0.17.3 から 0.17.4 へ引き上げ.
- Bump minimum `tox` requirement from 4.67.1 to 4.67.13.  
  `tox` の最小要件を 4.67.1 から 4.67.13 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.37.0 to 1.37.7.  
  `tox-uv` の最小要件を 1.37.0 から 1.37.7 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.73 to 0.1.1.  
  `zensical` の最小要件を 0.0.73 から 0.1.1 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20260906 to 6.0.12.20261103.  
  `types-pyyaml` の最小要件を 6.0.12.20260906 から 6.0.12.20261103 へ引き上げ.
- Update the `ty` hook from 0.0.93 to 0.0.101 and bump the minimum requirement from 0.0.93 to 0.0.100.  
  `ty` hook を 0.0.93 から 0.0.101 へ更新し、最小要件を 0.0.93 から 0.0.100 へ引き上げ.
- Raise the minimum `typer` requirement from 0.27.3 to 0.29.0.  
  `typer` の最小要件を 0.27.3 から 0.29.0 へ引き上げ.

## [0.4.10] - 2026-10-28

### Added

- Add a security policy with instructions for privately reporting vulnerabilities.  
  脆弱性を非公開で報告するための手順を含むセキュリティポリシーを追加.
- Add a pull request template to guide contributors through describing and validating changes.
  変更内容と検証結果を記載するための Pull Request テンプレートを追加.
- Add an accessibility statement covering goals, contributor guidance, and reporting barriers.  
  改善目標, 貢献時の指針, 利用上の障壁の報告方法をまとめたアクセシビリティ方針を追加.

### Changed

- Update the cspell hook to 10.4.0.  
  cspell hook を 10.4.0 へ更新.
- Raise the minimum `uv_build` requirement from 0.13.5 to 0.13.6.  
  `uv_build` の最小要件を 0.13.5 から 0.13.6 へ引き上げ.  
- Bump minimum `ruff` requirement from 0.17.2 to 0.17.3.  
  `ruff` の最小要件を 0.17.2 から 0.17.3 へ引き上げ.
- Update the Python versions used for testing to 3.14.10 and 3.15.2.  
  テストに使用する Python のバージョンを 3.14.10 と 3.15.2 に更新.
- Bump minimum `ty` requirement from 0.0.91 to 0.0.93.  
  `ty` の最小要件を 0.0.91 から 0.0.93 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.72 to 0.0.73.  
  `zensical` の最小要件を 0.0.72 から 0.0.73 へ引き上げ.

## [0.4.9] - 2026-10-24

### Changed

- Add test with python 3.15.  
  python 3.15 のテストを追加.
- Switch type checking from `mypy` to `ty`.  
  型チェックを `mypy` から `ty` へ変更.
- Raise the minimum `uv_build` requirement from 0.12.23 to 0.13.5.  
  `uv_build` の最小要件を 0.12.23 から 0.13.5 へ引き上げ.  
- Bump minimum `python-slugify` requirement from 9.1.2 to 9.1.3.  
  `python-slugify` の最小要件を 9.1.2 から 9.1.3 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.10 to 0.17.2.  
  `ruff` の最小要件を 0.16.10 から 0.17.2 へ引き上げ.
- Bump minimum `tox` requirement from 4.64.9 to 4.67.1.  
  `tox` の最小要件を 4.64.9 から 4.67.1 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.68 to 0.0.72.  
  `zensical` の最小要件を 0.0.68 から 0.0.72 へ引き上げ.
- Bump minimum `types-pyyaml` requirement from 6.0.12.20260815 to 6.0.12.20260906.  
  `types-pyyaml` の最小要件を 6.0.12.20260815 から 6.0.12.20260906 へ引き上げ.

## [0.4.8] - 2026-10-17

### Changed

- Raise the minimum `uv_build` requirement from 0.12.22 to 0.12.23.  ([#211])  
  `uv_build` の最小要件を 0.12.22 から 0.12.23 へ引き上げ.
- Raise the minimum `typer` requirement from 0.27.2 to 0.27.3.  ([#211])  
  `typer` の最小要件を 0.27.2 から 0.27.3 へ引き上げ.
- Bump minimum `tox` requirement from 4.64.7 to 4.64.9. ([#208])  
  `tox` の最小要件を 4.64.7 から 4.64.9 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.67 to 0.0.68. ([#208])  
  `zensical` の最小要件を 0.0.67 から 0.0.68 へ引き上げ.
- Updates `j178/prek-action` from 3.0.0 to 3.0.1. ([#209])  
  `j178/prek-action`を 3.0.0 から 3.0.1 へ引き上げ.

## [0.4.7] - 2026-10-13

### Changed

- Raise the minimum `uv_build` requirement from 0.12.21 to 0.12.22.  
  `uv_build` の最小要件を 0.12.21 から 0.12.22 へ引き上げ.
- Raise the minimum `mypy` requirement from 2.3.1 to 2.4.0.  
  `mypy` の最小要件を 2.3.1 から 2.4.0 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.9 to 0.16.10.  
  `ruff` の最小要件を 0.16.9 から 0.16.10 へ引き上げ.
- Bump minimum `tox` requirement from 4.64.6 to 4.64.7.  
  `tox` の最小要件を 4.64.6 から 4.64.7 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.36.0 to 1.36.1.  
  `tox-uv` の最小要件を 1.36.0 から 1.36.1 へ引き上げ.
- Align Ruff lint rules with formatter compatibility guidance and use the repository configuration in VS Code; reformat Python source and tests accordingly. ([#204])  
  Ruff の lint ルールを formatter との互換性に関する公式ガイダンスに合わせ、VS Code でもリポジトリの設定を使用するよう変更. 変更後のルールに合わせて Python ソースとテストを再整形. ([#204])

### Fixed

- Remove the ignored coverage `include` setting to eliminate the `include-ignored` warning without changing coverage measurement targets.  
  無視されていた coverage の `include` 設定を削除し、計測対象を変更せずに `include-ignored` 警告を解消.

## [0.4.6] - 2026-10-12

### Changed

- Bump minimum `prek` requirement from 0.5.3 to 0.5.4. ([#198])  
  `prek` の最小要件を 0.5.3 から 0.5.4 へ引き上げ.
- Bump minimum `python-slugify` requirement from 9.1.1 to 9.1.2. ([#198])  
  `python-slugify` の最小要件を 9.1.1 から 9.1.2 へ引き上げ.
- Bump minimum `tox` requirement from 4.64.3 to 4.64.4. ([#198])  
  `tox` の最小要件を 4.64.3 から 4.64.4 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.65 to 0.0.66. ([#198])  
  `zensical` の最小要件を 0.0.65 から 0.0.66 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.12.19 to 0.12.21.  
  `uv_build` の最小要件を 0.12.19 から 0.12.21 へ引き上げ.
- Bump minimum `tox` requirement from 4.64.4 to 4.64.6.  
  `tox` の最小要件を 4.64.4 から 4.64.6 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.66 to 0.0.67.  
  `zensical` の最小要件を 0.0.66 から 0.0.67 へ引き上げ.
- Manage `prek` and `zizmor` with `mise` instead of Python development dependencies, and configure the default pre-commit hook types and stages.  
  `prek` と `zizmor` を Python の開発依存関係ではなく `mise` で管理し, pre-commit hook のデフォルトの種類と stage を設定.
- Update the cspell hook to 10.3.0.  
  cspell hook を 10.3.0 へ更新.
- Update the documentation and pre-commit autoupdate workflows for the current tooling.  
  ドキュメントと pre-commit autoupdate workflow を現在のツール構成に合わせて更新.
- Configure `pinact` and `zizmor` pre-commit hooks to pin and audit GitHub Actions, with a 10-day minimum age check in `pinact`.  
  GitHub Actions のピン留めと監査を行う `pinact` と `zizmor` の pre-commit hook を設定し, `pinact` で最低経過日数 10 日を検証.
- Run `uv run scripts/pinact.py` from the dependency tox environment and the Pinact pre-commit hook to use GitHub CLI authentication automatically, passing the token only to Pinact rather than all tox environments; GitHub CLI must be installed and authenticated with `gh auth login`.  
  dependency tox 環境と Pinact pre-commit hook から `uv run scripts/pinact.py` を実行し, GitHub CLI の認証を自動利用. トークンは全 tox 環境ではなく Pinact にのみ渡す. GitHub CLI のインストールと `gh auth login` による認証が必要.

## [0.4.5] - 2026-10-07

### Added

- Add repository-specific Copilot instructions and agents for issue creation, pull request reviews, skill authoring, and zensical documentation.  
  issue 作成、pull request review、skill 作成、zensical ドキュメント向けの repository-specific Copilot instructions と agents を追加.

### Changed

- Update the README and English and Japanese guides to use `prek`, clarify setup and VBA extraction workflows, and standardize the Rubberduck Add-in spelling.  
  README と英語・日本語のガイドを `prek` に対応させ, 環境構築と VBA 抽出の手順を明確化し, Rubberduck Add-in の表記を統一.
- Refine repository skills for issue creation, review responses, skill authoring, and zensical documentation.  
  issue 作成、review response、skill 作成、zensical ドキュメント用の repository skill 手順を整理.
- Raise the minimum `uv_build` requirement from 0.12.15 to 0.12.19.  
  `uv_build` の最小要件を 0.12.15 から 0.12.19 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.63 to 0.0.65.  
  `zensical` の最小要件を 0.0.63 から 0.0.65 へ引き上げ.
- Bump minimum `python-slugify` requirement from 9.1.0 to 9.1.1.  
  `python-slugify` の最小要件を 9.1.0 から 9.1.1 へ引き上げ.
- Bump minimum `tox` requirement from 4.63.0 to 4.64.3.  
  `tox` の最小要件を 4.63.0 から 4.64.3 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.8 to 0.16.9.  
  `ruff` の最小要件を 0.16.8 から 0.16.9 へ引き上げ.
- Bump minimum `tox` requirement from 4.61.5 to 4.63.0. ([#189])  
  `tox` の最小要件を 4.61.5 から 4.63.0 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.62 to 0.0.63. ([#189])  
  `zensical` の最小要件を 0.0.62 から 0.0.63 へ引き上げ.
- Bump minimum `python-slugify` requirement from 9.0.0 to 9.1.0. ([#189])  
  `python-slugify` の最小要件を 9.0.0 から 9.1.0 へ引き上げ.

## [0.4.4] - 2026-09-27

### Changed

- Raise the minimum `uv_build` requirement from 0.12.13 to 0.12.15.  
  `uv_build` の最小要件を 0.12.13 から 0.12.15 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.61 to 0.0.62. ([#184])  
  `zensical` の最小要件を 0.0.61 から 0.0.62 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.7 to 0.16.8.  
  `ruff` の最小要件を 0.16.7 から 0.16.8 へ引き上げ.
- Bump minimum `tox` requirement from 4.61.4 to 4.61.5.  
  `tox` の最小要件を 4.61.4 から 4.61.5 へ引き上げ.

## [0.4.3] - 2026-09-24

### Changed

- Replace `pre-commit` with `prek`.  
  `pre-commit` を `prek` に置き換え.
- Add `zizmor` and `pinact` to validate and pin GitHub Actions workflow dependencies, including disabling checkout credential persistence.  
  GitHub Actions workflow の依存関係を検証・固定するため, `zizmor` と `pinact` を追加し, checkout の認証情報永続化を無効化.
- Change the documentation to support multiple languages.  
  ドキュメントを多言語対応に変更.
- Add permalinks to headings in the English and Japanese documentation.  
  英語と日本語のドキュメントの見出しに permalink を追加.
- Raise the minimum `uv_build` requirement from 0.12.10 to 0.12.13.  
  `uv_build` の最小要件を 0.12.10 から 0.12.13 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.6 to 0.16.7.  
  `ruff` の最小要件を 0.16.6 から 0.16.7 へ引き上げ.
- Bump minimum `tox` requirement from 4.61.2 to 4.61.4.  
  `tox` の最小要件を 4.61.2 から 4.61.4 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.60 to 0.0.61.  
  `zensical` の最小要件を 0.0.60 から 0.0.61 へ引き上げ.


## [0.4.2] - 2026-09-19

### Changed

- Raise the minimum `uv_build` requirement from 0.12.9 to 0.12.10.  
  `uv_build` の最小要件を 0.12.9 から 0.12.10 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.5 to 0.16.6. ([#172])  
  `ruff` の最小要件を 0.16.5 から 0.16.6 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.59 to 0.0.60.  
  `zensical` の最小要件を 0.0.59 から 0.0.60 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.58 to 0.0.59. ([#172])  
  `zensical` の最小要件を 0.0.58 から 0.0.59 へ引き上げ.

## [0.4.1] - 2026-09-13

### Added

- Add a scheduled GitHub Actions workflow to automatically update pre-commit hooks and open a pull request for the changes.  
  pre-commit フックを自動更新し, 変更時にプルリクエストを作成する GitHub Actions workflow を追加.

### Changed

- Update the documentation workflow dependencies, including GitHub Actions versions and `uv`.  
  GitHub Actions と `uv` を含むドキュメント workflow の依存関係を更新.
- Group Dependabot updates for development dependencies under `python-packages`.  
  Dependabot の開発依存関係の更新を `python-packages` グループにまとめるよう変更.
- Bump `astral-sh/setup-uv` GitHub Action from 9.0.0 to 10.0.1 in documentation and pre-commit autoupdate workflows. ([#167])  
  ドキュメンテーションと pre-commit 自動更新 workflow で `astral-sh/setup-uv` GitHub Action を 9.0.0 から 10.0.1 へ引き上げ.
- Expand automated test coverage for CLI and helper branches to 100%.  
  CLI とヘルパーの分岐に対する自動テストカバレッジを100%に拡張.
- Raise the minimum `typer` requirement from 0.27.1 to 0.27.2. ([#163])  
  `typer` の最小要件を 0.27.1 から 0.27.2 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.12.5 to 0.12.9.  
  `uv_build` の最小要件を 0.12.5 から 0.12.9 へ引き上げ.
- Raise the minimum `pytest-randomly` requirement from 4.1.0 to 5.0.0.  
  `pytest-randomly` の最小要件を 4.1.0 から 5.0.0 へ引き上げ.
- Update the `cspell` pre-commit hook from 10.0.1 to 10.2.0.  
  `cspell` の pre-commit フックを 10.0.1 から 10.2.0 へ更新.
- Bump minimum `zensical` requirement from 0.0.57 to 0.0.58. ([#168])  
  `zensical` の最小要件を 0.0.57 から 0.0.58 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.55 to 0.0.57. ([#155])  
  `zensical` の最小要件を 0.0.55 から 0.0.57 へ引き上げ.
- Bump minimum `tox` requirement from 4.60.1 to 4.61.2. ([#165])  
  `tox` の最小要件を 4.60.1 から 4.61.2 へ引き上げ.
- Bump minimum `tox` requirement from 4.60.0 to 4.60.1. ([#156])  
  `tox` の最小要件を 4.60.0 から 4.60.1 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.4 to 0.16.5. ([#164])  
  `ruff` の最小要件を 0.16.4 から 0.16.5 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.3 to 0.16.4. ([#157])  
  `ruff` の最小要件を 0.16.3 から 0.16.4 へ引き上げ.

## [0.4.0] - 2026-08-28

### Added

- Add VBA detection and extraction support for Word documents (`.docm`, `.dotm`) and PowerPoint presentations (`.pptm`, `.potm`). ([#139])  
  Word 文書（`.docm`、`.dotm`）と PowerPoint プレゼンテーション（`.pptm`、`.potm`）のVBA検出・抽出に対応.

### Changed

- Rename the hook id from `check-excel-book-version` to `check-office-file-integrity` and keep the former id as a deprecated compatibility alias. ([#153])  
  hook id を `check-excel-book-version` から `check-office-file-integrity` に変更し, 旧 id は非推奨の互換 alias として維持.
- Raise the minimum `uv_build` requirement from 0.12.1 to 0.12.5.  
  `uv_build` の最小要件を 0.12.1 から 0.12.5 へ引き上げ.
- Raise the minimum `mypy` requirement from 2.3.0 to 2.3.1.  
  `mypy` の最小要件を 2.3.0 から 2.3.1 へ引き上げ.
- Raise the minimum `typer` requirement from 0.27.0 to 0.27.1. ([#147])  
  `typer` の最小要件を 0.27.0 から 0.27.1 へ引き上げ.
- Bump minimum `pre-commit` requirement from 4.6.1 to 4.6.2. ([#149])  
  `pre-commit` の最小要件を 4.6.1 から 4.6.2 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.53 to 0.0.55.  
  `zensical` の最小要件を 0.0.53 から 0.0.55 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.52 to 0.0.53. ([#150])  
  `zensical` の最小要件を 0.0.52 から 0.0.53 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.2 to 0.16.3.  
  `ruff` の最小要件を 0.16.2 から 0.16.3 へ引き上げ.
- Bump minimum `ruff` requirement from 0.16.1 to 0.16.2. ([#151])  
  `ruff` の最小要件を 0.16.1 から 0.16.2 へ引き上げ.
- Bump minimum `tox` requirement from 4.59.0 to 4.60.0.  
  `tox` の最小要件を 4.59.0 から 4.60.0 へ引き上げ.
- Bump minimum `tox` requirement from 4.58.0 to 4.59.0. ([#152])  
  `tox` の最小要件を 4.58.0 から 4.59.0 へ引き上げ.

## [0.3.14] - 2026-08-12

### Changed

- Raise the minimum `uv_build` requirement from 0.11.31 to 0.12.1.  
  `uv_build` の最小要件を 0.11.31 から 0.12.1 へ引き上げ.
- Bump minimum `ruff` requirement from 0.15.22 to 0.16.1.  
  `ruff` の最小要件を 0.15.22 から 0.16.1 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.51 to 0.0.52.  
  `zensical` の最小要件を 0.0.51 から 0.0.52 へ引き上げ.

## [0.3.13] - 2026-08-02

### Changed

- Change Dependabot to run weekly on Fridays at 18:00 JST.  
  Dependabot の更新チェックを毎週金曜日 18:00 JST に実行するよう変更.
- Bump minimum `ruff` requirement from 0.15.21 to 0.15.22. ([#126])  
  `ruff` の最小要件を 0.15.21 から 0.15.22 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.11.29 to 0.11.31.  
  `uv_build` の最小要件を 0.11.29 から 0.11.31 へ引き上げ.
- Bump minimum `pre-commit` requirement from 4.6.0 to 4.6.1.  
  `pre-commit` の最小要件を 4.6.0 から 4.6.1 へ引き上げ.
- Bump minimum `pre-commit-uv` requirement from 4.2.2 to 4.3.0.  
  `pre-commit-uv` の最小要件を 4.2.2 から 4.3.0 へ引き上げ.
- Bump minimum `tox` requirement from 4.56.4 to 4.58.0.  
  `tox` の最小要件を 4.56.4 から 4.58.0 へ引き上げ.
- Bump minimum `tox-uv` requirement from 1.35.2 to 1.36.0.  
  `tox-uv` の最小要件を 1.35.2 から 1.36.0 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.50 to 0.0.51.  
  `zensical` の最小要件を 0.0.50 から 0.0.51 へ引き上げ.
- Expand automated test coverage for CLI and helper error-handling branches, including Windows-only import fallback, subprocess timeout recovery, staging-status failure exits, log stream encoding guards, and module main entrypoint invocation.  
  Windows 専用 import フォールバック, subprocess タイムアウト復旧, ステージ状態取得失敗時の終了, ログストリームエンコーディングのガード分岐, モジュール main エントリポイント呼び出しを含む CLI/ヘルパーのエラーハンドリング分岐に対する自動テストカバレッジを拡張.
- Update contributing and skill documentation pages for English/Japanese guidance consistency.  
  英語/日本語ガイダンスの整合性向上のため, Contributing と Skill のドキュメントを更新.

### Fixed

- Stabilize extract-related tests by migrating temporary extraction outputs from `.VBA` to `.test`, isolating fixture output folders, and avoiding git staging side effects during test execution.  
  テスト実行中の git ステージ副作用を回避しつつ, 一時的な展開出力を `.VBA` から `.test` へ移行し, fixture の出力フォルダを分離して extract 関連テストを安定化.
- Improve Utf8Converter test reliability for option branches and binary-probe fallback behavior, including OSError handling.  
  オプション分岐とバイナリ判定フォールバック（OSError ハンドリングを含む）に対する Utf8Converter テストの信頼性を改善.

## [0.3.12] - 2026-07-26

### Fixed

- Log Excel workbook/application cleanup failures at debug level so COM teardown issues remain traceable without masking the original command outcome.  
  Excel ワークブック/アプリケーションのクリーンアップ失敗を debug レベルで記録し, 元のコマンド結果を覆い隠さずに COM 終了処理の問題を追跡できるように修正.
- Force UTF-8 for command log output stream on Windows so Japanese workbook filenames do not become mojibake in consumers decoding logs as UTF-8. ([#121])  
  Windows でコマンドのログ出力ストリームを UTF-8 に固定し, UTF-8 としてログを読む側で日本語ワークブック名が文字化けしないように修正. ([#121])

### Changed

- Raise the minimum `typer` requirement from 0.26.8 to 0.27.0.
  `typer` の最小要件を 0.26.8 から 0.27.0 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.11.28 to 0.11.29.
  `uv_build` の最小要件を 0.11.28 から 0.11.29 へ引き上げ.
- Raise the minimum `mypy` requirement from 2.2.0 to 2.3.0.  
  `mypy` の最小要件を 2.2.0 から 2.3.0 へ引き上げ.
- Add `tox-uv`  
  `tox-uv`を追加

## [0.3.11] - 2026-07-20

### Changed

- Sync documentation version display with `pyproject.toml` by loading `[project].version` through Zensical macros.  
  Zensical の macros で `[project].version` を読み込み, ドキュメントのバージョン表示を `pyproject.toml` と同期.
- Harmonize impact color usage in demo images across the documentation.  
  ドキュメント全体でデモ画像のインパクトカラーを統一.
- Raise the minimum `mypy` requirement from 2.1.0 to 2.2.0. ([#110])  
  `mypy` の最小要件を 2.1.0 から 2.2.0 へ引き上げ.
- Bump minimum `tox` requirement from 4.56.1 to 4.56.4. ([#111])  
  `tox` の最小要件を 4.56.1 から 4.56.4 へ引き上げ.
- Bump minimum `ruff` requirement from 0.15.20 to 0.15.21. ([#112])  
  `ruff` の最小要件を 0.15.20 から 0.15.21 へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.11.26 to 0.11.28. ([#113])  
  `uv_build` の最小要件を 0.11.26 から 0.11.28 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.46 to 0.0.50. ([#114])  
  `zensical` の最小要件を 0.0.46 から 0.0.50 へ引き上げ.
- Update pre-commit hooks to `ruff` 0.15.21 and `mypy` 2.2.0.  
  pre-commit フックを `ruff` 0.15.21 と `mypy` 2.2.0 に更新.
- Update docs workflow to use `uv` 0.11.28.  
  ドキュメント用ワークフローで使用する `uv` を 0.11.28 に更新.

### Fixed

- Prevent `Workbook_Open` / `Auto_Open` from executing during `extract` by disabling Excel events and macro automation while opening workbooks. ([#107])  
  `extract` 実行時にワークブックを開く際, Excel のイベントとマクロ自動実行を無効化し, `Workbook_Open` / `Auto_Open` が実行されないように修正. ([#107])

## [0.3.10] - 2026-07-12

### Added

- Add project documentation.  
  プロジェクトドキュメントを追加.

### Changed

- Normalize `.pre-commit-hooks.yaml` descriptions to scalar strings for manifest validation compatibility.  
  マニフェスト検証との互換性のため, `.pre-commit-hooks.yaml` の description をスカラー文字列に正規化.
- Raise the minimum `typer` requirement from 0.26.7 to 0.26.8. ([#95])  
  `typer` の最小要件を0.26.7から0.26.8へ引き上げ.
- Raise the minimum `uv_build` requirement from 0.11.24 to 0.11.26. ([#96])  
  `uv_build` の最小要件を0.11.24から0.11.26へ引き上げ.
- Update docs workflow to use `uv` 0.11.26.  
  ドキュメント用ワークフローで使用する `uv` を 0.11.26 に更新.

## [0.3.9] - 2026-07-06

### Changed

- Raise the minimum `uv_build` requirement from 0.11.23 to 0.11.24. ([#86])  
  `uv_build` の最小要件を0.11.23から0.11.24へ引き上げ.
- Bump minimum `ruff` requirement from 0.15.18 to 0.15.20. ([#87])  
  `ruff` の最小要件を 0.15.18 から 0.15.20 へ引き上げ.
- Bump minimum `zensical` requirement from 0.0.45 to 0.0.46. ([#88])  
  `zensical` の最小要件を 0.0.45 から 0.0.46 へ引き上げ.
- Bump minimum `tox` requirement from 4.55.1 to 4.56.1. ([#89])  
  `tox` の最小要件を 4.55.1 から 4.56.1 へ引き上げ.

## [0.3.8] - 2026-06-30

### Changed

- Raise the minimum `uv_build` requirement from 0.11.22 to 0.11.23. ([#79])  
  `uv_build` の最小要件を0.11.22から0.11.23へ引き上げ.

## [0.3.7] - 2026-06-30

### Changed

- Raise the minimum `uv_build` requirement from 0.11.21 to 0.11.22. ([#79])  
  `uv_build` の最小要件を0.11.21から0.11.22へ引き上げ.
- Bump minimum `ruff` requirement from 0.15.17 to 0.15.18. ([#80])  
  `ruff` の最小要件を 0.15.17 から 0.15.18 へ引き上げ.
- Bump minimum `pytest` requirement from 9.1.0 to 9.1.1.  
  `pytest` の最小要件を 9.1.0 から 9.1.1 へ引き上げ.

### Fixed

- Make `ExcelVbaExporter.__del__` defensive for partially initialized instances and avoid re-raising exceptions during cleanup.  
  `ExcelVbaExporter.__del__` を部分初期化インスタンスでも安全に動作するようにし, クリーンアップ時に例外を再送出しないようにした.
- Handle pytest deprecation warnings in tests by updating test-side implementation details.  
  pytest の非推奨警告に対応するため, テスト実装の詳細を更新.


## [0.3.6] - 2026-06-25

### Changed

- Raise the minimum `uv_build` requirement from 0.11.19 to 0.11.21. ([#68])  
  `uv_build` の最小要件を0.11.19から0.11.21へ引き上げ.
- Switch document generation from MkDocs Material to Zensical.  
  ドキュメント生成ツールを MkDocs Material から Zensical に変更.
- Add Dependabot cooldown settings for dependency update pull requests.  
  Dependabot の依存関係更新 PR に cooldown 設定を追加.
- Bump minimum `pytest` requirement from 9.0.3 to 9.1.0.  
  `pytest` の最小要件を 9.0.3 から 9.1.0 へ引き上げ.

## [0.3.5] - 2026-06-14

### Changed

- Bump runtime dependencies to `pywin32>=312` and `typer>=0.26.7`, and refresh development dependency minimum versions.  
  ランタイム依存関係を `pywin32>=312` と `typer>=0.26.7` に引き上げ, 開発依存関係の最小バージョンを更新.
- Raise the minimum `uv_build` requirement from 0.11.17 to 0.11.19. ([#68])  
  `uv_build` の最小要件を0.11.17から0.11.19へ引き上げ.

## [0.3.4] - 2026-06-07

### Changed

- Raise the minimum `uv_build` requirement from 0.11.16 to 0.11.17. ([#59])  
  `uv_build` の最小要件を0.11.16から0.11.17へ引き上げ.

### Fixed

- Fix YAML indentation in README examples for the `.pre-commit-config.yaml` snippets.  
  README の `.pre-commit-config.yaml` 例の YAML インデントを修正.

## [0.3.3] - 2026-06-01

### Changed

- Raise the minimum `uv_build` requirement from 0.11.15 to 0.11.16 and refresh lockfile/tooling dependencies.  
  `uv_build` の最小要件を0.11.15から0.11.16へ引き上げ, lockfile/ツール依存関係を更新.

## [0.3.2] - 2026-06-01

### Added

- Add Dependabot configuration for the uv ecosystem with weekly update checks.  
  uv エコシステム向けに, 週次で更新確認する Dependabot 設定を追加.

### Fixed

- Fix runtime version constant from 0.3.0 to 0.3.2 after the 0.3.1 release.  
  0.3.1リリース後のランタイムバージョン定数を0.3.0から0.3.2に修正.  
- Prevent runtime version drift by verifying the hard-coded CLI version against pyproject.toml in tests.  
  ハードコードしたCLIバージョンをテストで pyproject.toml と照合することで, ランタイムバージョンのずれを再発しないようにした.

## [0.3.1] - 2026-05-31

### Fixed

- Refine Rubberduck Addin reference detection to avoid false positives from inactive/module-literal patterns and align detection with `Rubberduck.x32.tlb` / `Rubberduck.x64.tlb`. ([#55])  
  非アクティブな参照やモジュール内のリテラルによる誤検知を避けるように Rubberduck Addin 参照検知を改善し, `Rubberduck.x32.tlb` / `Rubberduck.x64.tlb` に合わせて判定するようにした.

## [0.3.0] - 2026-04-20

### Changed

- Detect staged changes introduced during `extract` execution and fail when staging state changes. ([#47])  
  `extract`実行中にステージ状態の変化を検知し, ステージ状態が変わった場合は失敗するようにする.
- Detect Rubberduck Addin references in check and fail when a reference exists. ([#49])  
  checkでRubberduck Addin参照を検知し, 参照がある場合は失敗するようにする.

## [0.2.0] - 2026-04-13

### Added

- Enable `check` on hotfix/ branches as well. ([#36])  
  `check`をhotfix/ブランチでも有効にする.
- Do not create `customUI` folder when customUI files are absent([#39])  
  customUI ファイルが存在しない場合に `customUI`フォルダを作成しないようにする.

### Changed

- Include file extension in extracted folder naming. ([#43])  
  展開フォルダ名にファイル拡張子を含める

### Fixed

- Fixed bug where non-macro Excel files were also being extracted. ([#40])  
  マクロ付きでないExcelファイルも展開されてしまうバグを修正.

## [0.1.3] - 2026-03-04

### Fixed

- Update pre-commit-config.yaml version in README.md  
  README.md の pre-commit-config.yaml内のversionを更新

## [0.1.2] - 2026-03-04

### Changed

- Skip opening workbook in `check` command for non-release branches. ([#28])  
  `check`コマンドで`release/`ブランチ以外のブランチでは, ワークブックを開かないようにする.

## [0.1.1] - 2026-02-25

### Fixed

- Fix when the code contains circled numbers such as ①, it crashes with an error. ([#24])  
  コード内に①などの丸数字を含むとエラーで落ちるのを修正

## [0.1.0] - 2026-02-24

### Added

- Add pre-commit hook ([#18]).  
  pre-commitフックの追加.

## [0.0.2] - 2026-02-16

### Added

- Add feature to trim trailing whitespace from VBA metadata ([#12]).  
  VBAコードの付加情報の行末空白削除機能を追加

### Fixed

- Fix @Folder annotation fails when parentheses are used ([#4]).  
  @Folderアノテーションにカッコを含むと失敗するを修正
- Fix Excel terminates unexpectedly when running the command ([#6]).  
  excelを使用中にコマンドを走らせると使用中のexcelが終了するのを修正
- Fix process stops with an error when the workbook contains a UserForm ([#8]).  
  ワークブックにユーザフォームが含まれているとエラーで停止するのを修正
- Fix process terminates with an error when running the check command while a workbook in the target directory is open in Excel ([#10]).  
  checkコマンドを実行するディレクトリのワークブックをEXCELで開いているときに, checkコマンドを実行するとエラーで停止するのを修正

## [0.0.1] - 2026-01-17

### Added

- Release as first version

[unreleased]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.20...HEAD
[0.4.20]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.19...v0.4.20
[0.4.19]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.18...v0.4.19
[0.4.18]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.17...v0.4.18
[0.4.17]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.16...v0.4.17
[0.4.16]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.15...v0.4.16
[0.4.15]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.14...v0.4.15
[0.4.14]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.13...v0.4.14
[0.4.13]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.12...v0.4.13
[0.4.12]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.11...v0.4.12
[0.4.11]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.10...v0.4.11
[0.4.10]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.9...v0.4.10
[0.4.9]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.8...v0.4.9
[0.4.8]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.7...v0.4.8
[0.4.7]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.6...v0.4.7
[0.4.6]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.5...v0.4.6
[0.4.5]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.4...v0.4.5
[0.4.4]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.3...v0.4.4
[0.4.3]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.2...v0.4.3
[0.4.2]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.1...v0.4.2
[0.4.1]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.4.0...v0.4.1
[0.4.0]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.14...v0.4.0
[0.3.14]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.13...v0.3.14
[0.3.13]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.12...v0.3.13
[0.3.12]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.11...v0.3.12
[0.3.11]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.10...v0.3.11
[0.3.10]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.9...v0.3.10
[0.3.9]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.8...v0.3.9
[0.3.8]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.7...v0.3.8
[0.3.7]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.6...v0.3.7
[0.3.6]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.5...v0.3.6
[0.3.5]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.4...v0.3.5
[0.3.4]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.3...v0.3.4
[0.3.3]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.2...v0.3.3
[0.3.2]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.1...v0.3.2
[0.3.1]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.1.3...v0.2.0
[0.1.3]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.1.2...v0.1.3
[0.1.2]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.1.1...v0.1.2
[0.1.1]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.1.0...v0.1.1
[0.1.0]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.0.2...v0.1.0
[0.0.2]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/compare/v0.0.1...v0.0.2
[0.0.1]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/releases/tag/v0.0.1
[#264]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/264
[#260]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/260
[#139]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/139
[#121]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/121
[#107]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/107
[#55]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/55
[#49]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/49
[#47]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/47
[#43]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/43
[#40]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/40
[#39]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/39
[#36]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/36
[#28]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/28
[#24]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/24
[#18]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/18
[#12]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/12
[#10]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/10
[#8]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/8
[#6]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/6
[#4]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/4

[#59]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/59
[#68]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/68
[#79]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/79
[#80]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/80
[#86]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/86
[#87]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/87
[#88]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/88
[#89]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/89
[#95]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/95
[#96]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/96
[#110]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/110
[#111]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/111
[#112]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/112
[#113]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/113
[#114]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/114
[#126]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/126
[#147]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/147
[#149]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/149
[#150]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/150
[#151]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/151
[#152]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/152
[#153]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/153
[#155]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/155
[#156]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/156
[#157]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/157
[#163]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/163
[#164]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/164
[#165]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/165
[#167]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/167
[#168]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/168
[#172]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/172
[#184]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/184
[#189]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/189
[#198]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/198
[#204]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/204
[#208]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/208
[#209]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/209
[#211]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/211
[#237]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/237
[#238]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/238
[#239]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/239
[#243]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/243
[#245]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/245
[#247]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/247
[#253]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/pull/253
[#262]: https://github.com/noda-hiroyuki-kit/pre-commit-vba/issues/262
