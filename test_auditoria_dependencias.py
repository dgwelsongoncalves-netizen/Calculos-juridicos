"""Testes das regras de auditoria_dependencias.py. Usam só dados sintéticos e não acessam a rede."""

import base64
import datetime as dt
import hashlib

import auditoria_dependencias as aud

TODAY = dt.date(2026, 12, 7)


def _valid_entry(**overrides):
    entry = {"versao": "1.0.0", "categoria": "bug", "motivo": "Quebra o build.",
             "revisar_em": dt.date(2027, 1, 1)}
    entry.update(overrides)
    return entry


def test_normalize_name_follows_pep503():
    assert aud.normalize_name("Foo_Bar.baz") == "foo-bar-baz"


def test_parse_requirements_separates_pinned_and_loose():
    text = "numpy==2.5.1  # comentário\npyasn1>=0.6.1\npyasn1_modules\n-r outro.txt\n\n"
    pinned, unpinned = aud.parse_requirements(text)
    assert pinned == {"numpy": "2.5.1"}
    assert unpinned == ["pyasn1>=0.6.1", "pyasn1_modules"]


def test_parse_requirements_skips_other_platform_markers():
    text = ('colorama==0.4.6 ; sys_platform == "nenhuma-plataforma"\n'
            'tzdata==2026.6 ; python_version >= "3"\n')
    pinned, unpinned = aud.parse_requirements(text)
    assert pinned == {"tzdata": "2026.6"}
    assert unpinned == []


def test_check_pins_flags_loose_mismatched_and_undeclared():
    findings = aud.check_pins(
        pinned={"numpy": "2.5.1", "pandas": "3.0.5"},
        unpinned=["pyasn1>=0.6.1"],
        installed={"numpy": "2.5.0", "pandas": "3.0.5", "pyasn1": "0.6.5", "extra-pkg": "1"},
        requirements_text="numpy==2.5.1",
    )
    by_package = {f.package: f for f in findings}
    assert by_package["pyasn1"].severity == aud.PENDING
    assert by_package["numpy"].severity == aud.PENDING
    assert "pandas" not in by_package
    assert by_package["extra-pkg"].severity == aud.WARNING
    assert by_package["requirements.txt"].severity == aud.WARNING  # sem --hash


def test_record_hash_detects_tampering(tmp_path):
    target = tmp_path / "modulo.py"
    target.write_bytes(b"print('original')\n")
    digest = base64.urlsafe_b64encode(hashlib.sha256(b"print('original')\n").digest())
    record_hash = "sha256=" + digest.rstrip(b"=").decode()
    assert aud.record_hash_matches(target, record_hash)
    target.write_bytes(b"print('alterado')\n")
    assert not aud.record_hash_matches(target, record_hash)


def test_resolve_module_uses_longest_prefix_inside_namespace():
    index = {"google.api_core": "google-api-core", "bcb": "python-bcb"}
    assert aud.resolve_module("bcb.sgs", index) == "python-bcb"
    assert aud.resolve_module("google.api_core.exceptions", index) == "google-api-core"
    # "google" é namespace compartilhado: google.genai não pode cair em outro pacote google-*.
    assert aud.resolve_module("google.genai", index) is None


def test_check_usage_reports_missing_import_and_unused_package():
    findings = aud.check_usage(
        imports={"google.genai": {"leitor.py"}, "pandas": {"nash.py"}, "json": {"nash.py"},
                 "nash": {"test_nash.py"}},
        index={"pandas": "pandas"},
        pinned={"pandas": "3.0.5", "xlrd": "2.0.2", "pytest": "9.1.1", "numpy": "2.5.1"},
        required_by={"numpy": {"pandas"}},
        tools={"pytest"},
        local_modules={"nash"},
    )
    assert [(f.package, f.severity) for f in findings] == [
        ("google.genai", aud.PENDING),
        ("xlrd", aud.WARNING),
    ]


def test_outdated_without_justification_is_pending():
    findings = aud.check_justifications({"lib": "2.0.0"}, {"lib": "1.0.0"}, {}, TODAY)
    assert len(findings) == 1 and findings[0].severity == aud.PENDING


def test_valid_justification_is_accepted():
    findings = aud.check_justifications(
        {"lib": "2.0.0"}, {"lib": "1.0.0"}, {"lib": _valid_entry()}, TODAY)
    assert findings == []


def test_justification_expires_and_must_match_installed_version():
    entry = _valid_entry(versao="0.9.0", revisar_em=dt.date(2026, 12, 1))
    [finding] = aud.check_justifications({"lib": "2.0.0"}, {"lib": "1.0.0"}, {"lib": entry}, TODAY)
    assert finding.severity == aud.PENDING
    assert "0.9.0" in finding.message and "vencido" in finding.message


def test_justification_rejects_unknown_category_and_empty_reason():
    entry = _valid_entry(categoria="preguiça", motivo="  ")
    [finding] = aud.check_justifications({"lib": "2.0.0"}, {"lib": "1.0.0"}, {"lib": entry}, TODAY)
    assert "motivo" in finding.message and "categoria" in finding.message


def test_leftover_justification_is_warning():
    findings = aud.check_justifications({}, {"lib": "2.0.0"}, {"lib": _valid_entry()}, TODAY)
    assert [(f.package, f.severity) for f in findings] == [("lib", aud.WARNING)]


class _FakeDist:
    def __init__(self, name, requires):
        self.metadata = {"Name": name}
        self.requires = requires


def test_reverse_dependencies_follows_requested_extras_only():
    dists = [
        _FakeDist("pip_audit", ["CacheControl[filecache] >= 0.13.0"]),
        _FakeDist("CacheControl", ["msgpack>=0.5", "filelock>=3.8.0 ; extra == 'filecache'",
                                   "redis ; extra == 'redis'"]),
    ]
    required_by = aud.reverse_dependencies(dists)
    assert required_by["cachecontrol"] == {"pip-audit"}
    assert required_by["filelock"] == {"cachecontrol"}
    assert required_by["msgpack"] == {"cachecontrol"}
    assert "redis" not in required_by  # extra que ninguém pediu
