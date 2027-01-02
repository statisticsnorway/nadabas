import shutil
import subprocess
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import prepare_verified_feed
from verify_release_source import verify


@pytest.mark.parametrize("channel", ["stable", "preview"])
def test_workbook_channels_require_exact_source_and_tag(tmp_path, channel):
    module = tmp_path / "vba/modules/InterfaceVersionUpdate.bas"
    module.parent.mkdir(parents=True)
    module.write_text('Private Const CURRENT_VERSION As String = "6.02.020"\n')
    tool = tmp_path / "signtool.exe"
    tool.touch()
    args = SimpleNamespace(sign_tool=tool, tag=f"workbook-{channel}-6.02.020")
    prepare_verified_feed.check_workbook_release(args, tmp_path)
    for tag in (
        "workbook-pilot-6.02.020",
        "workbook-stable-6.02.021",
        "workbook-preview-6.02.020-extra",
    ):
        args.tag = tag
        with pytest.raises(ValueError, match="committed VBA version"):
            prepare_verified_feed.check_workbook_release(args, tmp_path)


@pytest.mark.parametrize("option", ["--workbook", "--pilot-workbook"])
def test_workbook_catalog_requires_matching_signed_source(
    tmp_path, monkeypatch, option
):
    module = tmp_path / "vba/modules/InterfaceVersionUpdate.bas"
    module.parent.mkdir(parents=True)
    module.write_text('Private Const CURRENT_VERSION As String = "6.02.018"\n')
    tool = tmp_path / "signtool.exe"
    tool.touch()
    monkeypatch.setattr(
        prepare_verified_feed, "__file__", str(tmp_path / "tools/feed.py")
    )
    monkeypatch.setattr(subprocess, "check_output", lambda *a, **kw: "")
    monkeypatch.setattr(prepare_verified_feed, "verify", lambda *args: {})
    calls = []
    monkeypatch.setattr(subprocess, "run", lambda args, **kw: calls.append(args))
    monkeypatch.setattr(
        sys,
        "argv",
        [
            "prepare_verified_feed.py",
            option,
            str(tmp_path / "NADABAS.xlam"),
            "--allowed-signers",
            "allowed",
            "--feed-key",
            "key",
            "--sign-tool",
            str(tool),
            "--output",
            str(tmp_path / "output"),
            "--tag",
            "workbook-pilot-6.02.019",
        ],
    )
    with pytest.raises(ValueError, match="committed VBA version"):
        prepare_verified_feed.main()
    assert not calls


@pytest.mark.skipif(
    not shutil.which("ssh-keygen") or not shutil.which("git"),
    reason="Git and OpenSSH required",
)
def test_release_requires_approved_ssh_signature(tmp_path):
    repository = tmp_path / "repo"
    repository.mkdir()
    key = tmp_path / "ephemeral-key"
    subprocess.run(
        ["ssh-keygen", "-q", "-t", "ed25519", "-N", "", "-f", str(key)], check=True
    )
    allowed = tmp_path / "allowed_signers"
    allowed.write_text(
        "test-signer " + key.with_suffix(".pub").read_text(), encoding="utf-8"
    )

    def git(*args):
        return subprocess.run(
            ["git", "-C", str(repository), *args],
            check=True,
            capture_output=True,
            text=True,
        )

    git("init")
    git("config", "user.name", "Ephemeral Test")
    git("config", "user.email", "test@example.invalid")
    git("config", "gpg.format", "ssh")
    git("config", "user.signingkey", str(key))
    git("commit", "--allow-empty", "--no-gpg-sign", "-m", "Unsigned fixture")
    with pytest.raises(ValueError):
        verify(repository, "HEAD", allowed)
    git("commit", "--allow-empty", "-S", "-m", "Signed fixture")
    assert verify(repository, "HEAD", allowed)["sshSignature"] == "verified"
    with pytest.raises((ValueError, subprocess.CalledProcessError)):
        verify(repository, "--help", allowed)
    copied_policy = repository / "allowed_signers"
    copied_policy.write_text(allowed.read_text(), encoding="utf-8")
    with pytest.raises(ValueError):
        verify(repository, "HEAD", copied_policy)
    other_key = tmp_path / "other-key"
    subprocess.run(
        ["ssh-keygen", "-q", "-t", "ed25519", "-N", "", "-f", str(other_key)],
        check=True,
    )
    allowed.write_text(
        "other " + other_key.with_suffix(".pub").read_text(), encoding="utf-8"
    )
    with pytest.raises(subprocess.CalledProcessError):
        verify(repository, "HEAD", allowed)
