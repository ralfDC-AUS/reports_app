from __future__ import annotations

import ftplib
import posixpath
import uuid
from pathlib import Path

from settings_store import load_settings


BASE_DIR = Path(__file__).resolve().parent
GENERATED_DIR = BASE_DIR / "generated"
GENERATED_DIR.mkdir(exist_ok=True)


def supplier_download_context() -> dict:
    settings = load_settings()["supplier_download"]
    return {
        "supplier_profiles": settings["profiles"],
        "latest_supplier_files": _latest_supplier_files(),
    }


def download_supplier_file(form) -> tuple[dict, str]:
    profile = _connection_from_form(form)
    result, filename, _output_path = _download_from_profile(profile)
    return result, filename


def download_saved_supplier_file(supplier_key: str) -> tuple[dict, str, Path]:
    profiles = load_settings()["supplier_download"]["profiles"]
    if supplier_key not in profiles:
        raise ValueError("Choose a saved supplier.")
    return _download_from_profile(profiles[supplier_key])


def _download_from_profile(profile: dict) -> tuple[dict, str, Path]:
    label = profile["label"]
    protocol = profile["protocol"]
    host = profile["host"]
    username = profile["username"]
    password = profile["password"]
    remote_path = profile["remote_path"]
    local_filename = profile["local_filename"]
    port_text = profile["port"]

    if protocol not in {"ftp", "ftps", "sftp"}:
        raise ValueError("Choose FTP, FTPS, or SFTP.")
    if not host:
        raise ValueError("Enter the supplier host.")
    if not remote_path:
        raise ValueError("Enter the remote file path from FileZilla.")

    default_port = 22 if protocol == "sftp" else 990 if protocol == "ftps" else 21
    port = _parse_port(port_text, default_port)
    original_name = local_filename or posixpath.basename(remote_path.rstrip("/")) or "supplier-file"
    safe_name = _safe_filename(original_name)
    output_name = f"supplier-download-{uuid.uuid4().hex[:8]}-{safe_name}"
    output_path = GENERATED_DIR / output_name

    try:
        if protocol == "sftp":
            _download_sftp(host, port, username, password, remote_path, output_path)
        else:
            _download_ftp(protocol, host, port, username, password, remote_path, output_path)
    except Exception as exc:
        if output_path.exists():
            output_path.unlink()
        raise ValueError(f"Supplier download failed: {exc}") from exc

    return {
        "label": label,
        "protocol": protocol.upper(),
        "host": host,
        "remote_path": remote_path,
        "filename": safe_name,
        "size_bytes": output_path.stat().st_size,
    }, output_name, output_path


def generated_file_path(filename: str) -> Path:
    return GENERATED_DIR / Path(filename).name


def _latest_supplier_files() -> dict[str, dict[str, object]]:
    latest = {}
    for key, expected_name in {"windsor": "shopify_fullstockimport.csv", "lonbrook": "lonbrook.csv"}.items():
        matches = sorted(GENERATED_DIR.glob(f"supplier-download-*-{expected_name}"), key=lambda path: path.stat().st_mtime, reverse=True)
        if not matches:
            continue
        path = matches[0]
        latest[key] = {
            "filename": path.name,
            "size_bytes": path.stat().st_size,
            "modified": path.stat().st_mtime,
        }
    return latest


def _connection_from_form(form) -> dict:
    supplier_key = form.get("supplier_key", "").strip()
    if supplier_key:
        profiles = load_settings()["supplier_download"]["profiles"]
        if supplier_key not in profiles:
            raise ValueError("Choose a saved supplier.")
        return profiles[supplier_key]

    return {
        "label": "Custom",
        "protocol": form.get("protocol", "").strip().lower(),
        "host": form.get("host", "").strip(),
        "port": form.get("port", "").strip(),
        "username": form.get("username", "").strip(),
        "password": form.get("password", "").strip(),
        "remote_path": form.get("remote_path", "").strip(),
        "local_filename": form.get("local_filename", "").strip(),
    }


def _download_ftp(protocol: str, host: str, port: int, username: str, password: str, remote_path: str, output_path: Path) -> None:
    ftp_cls = ftplib.FTP_TLS if protocol == "ftps" else ftplib.FTP
    with ftp_cls(timeout=60) as ftp:
        ftp.connect(host, port)
        ftp.login(username or "anonymous", password or "")
        if protocol == "ftps":
            ftp.prot_p()
        with output_path.open("wb") as output_file:
            ftp.retrbinary(f"RETR {remote_path}", output_file.write)


def _download_sftp(host: str, port: int, username: str, password: str, remote_path: str, output_path: Path) -> None:
    try:
        import paramiko
    except ImportError as exc:
        raise ValueError("SFTP support needs the paramiko package installed in the app environment.") from exc

    transport = paramiko.Transport((host, port))
    try:
        transport.connect(username=username, password=password)
        sftp = paramiko.SFTPClient.from_transport(transport)
        try:
            sftp.get(remote_path, str(output_path))
        finally:
            sftp.close()
    finally:
        transport.close()


def _parse_port(value: str, default: int) -> int:
    if not value:
        return default
    try:
        port = int(value)
    except ValueError as exc:
        raise ValueError("Port must be a number.") from exc
    if port <= 0 or port > 65535:
        raise ValueError("Port must be between 1 and 65535.")
    return port


def _safe_filename(filename: str) -> str:
    cleaned = Path(filename).name.strip().replace(" ", "-")
    safe = "".join(char for char in cleaned if char.isalnum() or char in {".", "-", "_"})
    return safe or "supplier-file"
