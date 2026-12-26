# -*- coding: utf-8 -*-
"""Phase 3 extensibility tests: version SSOT, registries, mirrors, and installer polish."""
from __future__ import annotations

import ast
import os
import pathlib
import sys
import tempfile
import unittest

ROOT = pathlib.Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from app import page_registry
from engine import ai_ops, registry, store, update_ops, version
from engine.convert_modules import dispatch
import installer_entry
from scripts import release


class TestVersionSSOT(unittest.TestCase):
    def test_version_matches_release_script_and_user_agents(self):
        self.assertEqual(release.version(), version.APP_VERSION)
        self.assertIn(version.APP_VERSION, ai_ops._USER_AGENT)
        self.assertIn(version.APP_VERSION, update_ops._USER_AGENT)
        pyproject = (ROOT / 'pyproject.toml').read_text(encoding='utf-8')
        self.assertIn(f'version = "{version.APP_VERSION}"', pyproject)

    def test_main_and_pages_reference_version_ssot(self):
        main_src = (ROOT / 'app' / 'main.py').read_text(encoding='utf-8')
        self.assertIn('from engine.version import APP_NAME, APP_VERSION', main_src)
        self.assertIn('from app.page_registry import', main_src)
        info_src = (ROOT / 'app' / 'pages' / 'special' / 'info_pages.py').read_text(encoding='utf-8')
        self.assertNotIn("'5.6.0'", info_src)
        self.assertNotIn("'198 项离线操作'", info_src)
        settings_src = (ROOT / 'app' / 'pages' / 'special' / 'settings_page.py').read_text(encoding='utf-8')
        self.assertNotIn("'5.11.0'", settings_src)


class TestRegistries(unittest.TestCase):
    def test_page_registry_contracts(self):
        specs = page_registry.PAGE_SPECS
        self.assertEqual(len(specs), 23)
        self.assertEqual(len({s.page_id for s in specs}), 23)
        self.assertEqual(len({s.title for s in specs}), 23)
        headers = page_registry.section_headers()
        self.assertEqual(headers[1], '文档与媒体')
        self.assertEqual(headers[22], '智能助手')
        pinned = page_registry.pinned_definitions()
        self.assertEqual(len(pinned), 4)
        self.assertEqual(pinned[0][1], 'AI 工作台')
        self.assertEqual(len(page_registry.page_titles()), 23)
        self.assertEqual(page_registry.find_page_index('ai'), 22)
        self.assertEqual(page_registry.find_page_index('格式转换'), 10)
        self.assertEqual(page_registry.find_page_index('不存在'), -1)

    def test_convert_dispatch_is_single_source_of_truth(self):
        self.assertEqual(len(dispatch.CONVERTER_SPECS), len(dispatch.CONVERTERS))
        self.assertEqual(len(dispatch.CONVERTER_SPECS), len(dispatch.CONVERT_LIST))
        self.assertEqual(len({s.key for s in dispatch.CONVERTER_SPECS}), len(dispatch.CONVERTER_SPECS))
        self.assertIn('.pdf', dispatch.supported_exts('pdf2word'))
        self.assertEqual(dispatch.supported_exts('unknown_key'), ())

        cp_src = (ROOT / 'app' / 'pages' / 'convert_page.py').read_text(encoding='utf-8')
        tree = ast.parse(cp_src)
        imported = any(
            isinstance(n, ast.ImportFrom)
            and n.module == 'engine.convert_modules.dispatch'
            and any(a.name == 'CONVERT_LIST' for a in n.names)
            for n in ast.walk(tree)
        )
        self.assertTrue(imported, 'convert_page.py must import CONVERT_LIST from dispatch')

    def test_operation_registry_contracts(self):
        specs = registry.OPERATION_SPECS
        self.assertGreaterEqual(registry.operation_count(), 200)
        self.assertEqual(len({s.op_id for s in specs}), len(specs))
        self.assertIsNotNone(registry.find_operation('Word 工具', '查找替换'))
        self.assertIsNotNone(registry.find_operation('text', 'md2docx'))
        self.assertIsNotNone(registry.find_operation('convert', 'pdf2word'))
        self.assertIsNotNone(registry.get_operation('convert.pdf_ocr_word'))
        self.assertEqual(
            registry.find_operation('convert', 'pdf2word').extra_options.get('convert'),
            'pdf2word',
        )
        ref = registry.normalize_preset_ref({'page': '文本工具', 'op': '查找替换'})
        self.assertEqual(ref.get('op_id'), 'text.replace')
        self.assertEqual(len(registry.list_operations('convert')), len(dispatch.CONVERTER_SPECS))


class TestUpdateMirrorsAndProxy(unittest.TestCase):
    def test_update_config_contract_preserved_and_mirrors_roundtrip(self):
        with tempfile.TemporaryDirectory() as td:
            ps = store.ParamStore(os.path.join(td, 'params.json'))
            self.assertEqual(ps.load_update_config(), {'mode': 'auto', 'custom_proxy': ''})
            self.assertEqual(ps.load_update_mirrors(), [])
            ps.save_update_mirrors([
                {'name': 'Corp', 'prefix': 'https://mirror.corp.example'},
                {'name': 'Dup', 'prefix': 'https://mirror.corp.example/'},
                {'name': 'Bad', 'prefix': 'ftp://bad.example/'},
                ('Alt', 'https://alt.example/gh'),
            ])
            loaded = ps.load_update_mirrors()
            self.assertEqual(len(loaded), 2)
            self.assertEqual(loaded[0]['prefix'], 'https://mirror.corp.example/')
            self.assertEqual(loaded[1]['prefix'], 'https://alt.example/gh/')
            # Default update_config remains untouched exact 2-key dict
            self.assertEqual(ps.load_update_config(), {'mode': 'auto', 'custom_proxy': ''})

            eff = update_ops.get_effective_mirrors(store=ps)
            self.assertEqual(eff[0], ('Corp', 'https://mirror.corp.example/'))
            self.assertIn(update_ops.BUILTIN_GITHUB_PROXIES[0], eff)

    def test_classify_custom_proxy_named_https_port(self):
        self.assertEqual(
            update_ops.classify_custom_proxy('http://127.0.0.1:7890'),
            ('http_proxy', 'http://127.0.0.1:7890'),
        )
        self.assertEqual(
            update_ops.classify_custom_proxy('https://gh-proxy.com'),
            ('mirror_prefix', 'https://gh-proxy.com/'),
        )
        self.assertEqual(
            update_ops.classify_custom_proxy('https://127.0.0.1:8443'),
            ('http_proxy', 'https://127.0.0.1:8443'),
        )
        self.assertEqual(
            update_ops.classify_custom_proxy('https://proxy.corp:8443'),
            ('http_proxy', 'https://proxy.corp:8443'),
        )


class TestInstallerPolish(unittest.TestCase):
    def test_normalize_browse_dir_no_double_append(self):
        already = os.path.join('/tmp', 'Programs', installer_entry.APP_DIR)
        self.assertEqual(installer_entry._normalize_browse_dir(already), os.path.normpath(already))
        parent = os.path.join('/tmp', 'Programs')
        self.assertEqual(
            installer_entry._normalize_browse_dir(parent),
            os.path.join(os.path.normpath(parent), installer_entry.APP_DIR),
        )
        self.assertEqual(installer_entry._normalize_browse_dir(''), '')

    def test_detect_legacy_install_dir(self):
        with tempfile.TemporaryDirectory() as td:
            self.assertEqual(installer_entry.detect_legacy_install_dir(td), '')
            leg = os.path.join(td, installer_entry.INSTALL_ROOT_DEFAULT, installer_entry.LEGACY_APP_DIRS[0])
            os.makedirs(leg)
            with open(os.path.join(leg, installer_entry.LEGACY_EXES[0]), 'wb') as fh:
                fh.write(b'MZ')
            self.assertEqual(installer_entry.detect_legacy_install_dir(td), os.path.abspath(leg))

    def test_target_path_denylist_blocks_appdata_and_desktop(self):
        dk = installer_entry.desktop_dir()
        if dk:
            with self.assertRaises(ValueError):
                installer_entry._target_path(dk)
        home = os.path.expanduser('~')
        with self.assertRaises(ValueError):
            installer_entry._target_path(home)

    def test_uninstaller_noninteractive_guard_and_root_cleanup(self):
        with tempfile.TemporaryDirectory() as td:
            installer_entry.write_uninstaller(td, {'version': '5.13.0'}, install_target=td)
            ps = (pathlib.Path(td) / 'uninstall.ps1').read_text(encoding='utf-8-sig')
            self.assertIn('[Environment]::UserInteractive', ps)
            self.assertIn('[Console]::IsInputRedirected', ps)
            self.assertIn('[IO.Directory]::Delete($root)', ps)
            for app_dir in installer_entry._VALID_APP_DIRS:
                self.assertIn(app_dir, ps)


if __name__ == '__main__':
    unittest.main(verbosity=2)
