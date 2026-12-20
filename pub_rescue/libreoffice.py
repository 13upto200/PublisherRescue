"""4-stage LibreOffice detection, portable runtime resolution, and installer helper."""

from __future__ import annotations

from dataclasses import dataclass
import os
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Sequence

IO_REPARSE_TAG_MOUNT_POINT = 0xA0000003
IO_REPARSE_TAG_SYMLINK = 0xA000000C

ALLOWED_SOFFICE_NAMES: frozenset[str] = frozenset(
    {
        "soffice.com",
        "soffice.exe",
        "soffice",
        "soffice.bin",
        "libreoffice",
        "libreoffice.exe",
    }
)
ALLOWED_INSTALLER_SUFFIXES: frozenset[str] = frozenset({".msi", ".exe"})

PORTABLE_RELATIVE_CANDIDATES: tuple[str, ...] = (
    "runtime/LibreOfficePortable/App/libreoffice/program/soffice.com",
    "runtime/LibreOfficePortable/App/libreoffice/program/soffice.exe",
    "LibreOfficePortable/App/libreoffice/program/soffice.com",
    "LibreOfficePortable/App/libreoffice/program/soffice.exe",
    "runtime/libreoffice/program/soffice.com",
    "runtime/libreoffice/program/soffice.exe",
    "libreoffice/program/soffice.com",
    "libreoffice/program/soffice.exe",
)

INSTALLER_GLOB_PATTERNS: tuple[str, ...] = (
    "LibreOffice_*_Win_x86-64.msi",
    "LibreOffice_*_Win_x64.msi",
    "LibreOffice*.msi",
    "LibreOfficePortable*.paf.exe",
    "LibreOffice*.exe",
)


def is_link_or_junction(path: str | Path) -> bool:
    """Returns True if path itself is a symlink or NTFS junction without following targets or blocking OneDrive files."""
    p = Path(path)
    try:
        if p.is_symlink():
            return True
    except OSError:
        return True

    isjunction_fn = getattr(os.path, "isjunction", None)
    if isjunction_fn is not None:
        try:
            if isjunction_fn(p):
                return True
        except OSError:
            pass

    try:
        st = os.lstat(p)
    except FileNotFoundError:
        return False
    except OSError:
        return True

    reparse_tag = int(getattr(st, "st_reparse_tag", 0))
    return reparse_tag in (IO_REPARSE_TAG_SYMLINK, IO_REPARSE_TAG_MOUNT_POINT)


def has_link_or_junction_in_chain(
    path: str | Path,
    stop_at: str | Path | None = None,
) -> bool:
    """Returns True if path or any ancestor directory up to stop_at (or filesystem root) is a symlink or junction."""
    stop_key: str | None = None
    if stop_at is not None:
        stop_abs = Path(os.path.abspath(os.fspath(stop_at)))
        if is_link_or_junction(stop_abs):
            return True
        stop_key = os.path.normcase(str(stop_abs))

    cur_raw = Path(path)
    while True:
        if str(cur_raw) not in ("", "."):
            if is_link_or_junction(cur_raw):
                return True
            if stop_key is not None and os.path.normcase(os.path.abspath(os.fspath(cur_raw))) == stop_key:
                break
        parent_raw = cur_raw.parent
        if parent_raw == cur_raw:
            break
        cur_raw = parent_raw

    cur = Path(os.path.abspath(os.fspath(path)))
    while True:
        if is_link_or_junction(cur):
            return True
        if stop_key is not None and os.path.normcase(str(cur)) == stop_key:
            break
        parent = cur.parent
        if parent == cur:
            break
        cur = parent
    return False


def _is_allowed_bundled_installer_file(path: Path) -> bool:
    """Checks that an installer candidate is a regular LibreOffice .msi/.exe file (not a symlink or uninstaller)."""
    if has_link_or_junction_in_chain(path):
        return False
    name_low = path.name.lower()
    if not name_low.startswith("libreoffice") or name_low.startswith("unins"):
        return False
    if path.suffix.lower() not in ALLOWED_INSTALLER_SUFFIXES:
        return False
    return path.is_file()


@dataclass(frozen=True)
class LibreOfficeDetection:
    """Result of the 4-stage LibreOffice discovery."""

    tier: str  # "manual" | "portable" | "system" | "installer" | "missing"
    status: str  # "ready" | "installer_ready" | "missing"
    soffice_path: Path | None
    installer_path: Path | None
    app_root: Path
    portable_profile_dir: Path | None = None
    detail: str = ""

    @property
    def is_ready(self) -> bool:
        return self.status == "ready" and self.soffice_path is not None

    def to_dict(self) -> dict:
        return {
            "tier": self.tier,
            "status": self.status,
            "is_ready": self.is_ready,
            "soffice_path": str(self.soffice_path) if self.soffice_path else None,
            "installer_path": str(self.installer_path) if self.installer_path else None,
            "app_root": str(self.app_root),
            "portable_profile_dir": str(self.portable_profile_dir) if self.portable_profile_dir else None,
            "detail": self.detail,
        }


def get_app_root() -> Path:
    """Resolves the root folder of the application or standalone bundle."""
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        # Support both <bundle>/PUB-Rettung.exe and <bundle>/app/PUB-Rettung/PUB-Rettung.exe
        for candidate in (exe_dir, exe_dir.parent, exe_dir.parent.parent):
            if (candidate / "runtime").is_dir() or (candidate / "installer").is_dir():
                return candidate
        return exe_dir
    return Path(__file__).resolve().parent.parent


def _candidate_roots(app_root: Path | None = None) -> list[Path]:
    """Returns deduplicated root directories to inspect for portable runtime and installer."""
    if app_root is not None and has_link_or_junction_in_chain(app_root):
        return []
    primary = Path(app_root).resolve() if app_root is not None else get_app_root()
    roots = [primary]
    # Also check up to two parent levels if running inside app/PUB-Rettung or dist/PUB-Rettung
    if app_root is None and getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        for extra in (exe_dir, exe_dir.parent, exe_dir.parent.parent):
            if extra not in roots:
                roots.append(extra)
    return roots


def prefer_soffice_com(candidate: Path) -> Path:
    """Prefers soffice.com over soffice.exe on Windows for clean console/headless stdio."""
    if os.name == "nt" and candidate.name.lower() == "soffice.exe":
        com_sibling = candidate.with_name("soffice.com")
        if not is_link_or_junction(com_sibling) and com_sibling.is_file():
            return com_sibling
    return candidate


def _resolve_portable_profile_dir(soffice_path: Path) -> Path | None:
    """Finds an optional Data/settings portable profile directory next to a bundled LibreOffice."""
    program_dir = soffice_path.parent
    lo_root = program_dir.parent
    candidates = [
        lo_root / "Data" / "settings",
        lo_root.parent.parent / "Data" / "settings",  # LibreOfficePortable/Data/settings
    ]
    for cand in candidates:
        if not has_link_or_junction_in_chain(cand) and cand.is_dir():
            return cand
    return None


def find_portable_libreoffice(app_root: Path | None = None) -> Path | None:
    """Stage 1: Searches for a folder-based portable LibreOffice inside the application directory."""
    for root in _candidate_roots(app_root):
        if has_link_or_junction_in_chain(root):
            continue
        for rel in PORTABLE_RELATIVE_CANDIDATES:
            cand = root / Path(rel)
            if has_link_or_junction_in_chain(cand, stop_at=root):
                continue
            if cand.is_file() and cand.name.lower() in ALLOWED_SOFFICE_NAMES:
                return prefer_soffice_com(cand.resolve())
    return None


def find_bundled_installer(app_root: Path | None = None) -> Path | None:
    """Stage 2: Searches for a bundled offline LibreOffice installer (.msi / .paf.exe / .exe)."""
    for root in _candidate_roots(app_root):
        if has_link_or_junction_in_chain(root):
            continue
        installer_dir = root / "installer"
        if has_link_or_junction_in_chain(installer_dir, stop_at=root) or not installer_dir.is_dir():
            continue
        for pattern in INSTALLER_GLOB_PATTERNS:
            matches = sorted(
                (p for p in installer_dir.glob(pattern) if _is_allowed_bundled_installer_file(p)),
                key=lambda p: p.name.lower(),
                reverse=True,
            )
            if matches:
                return matches[0].resolve()
    return None


def _registry_libreoffice_candidates() -> list[Path]:
    """Reads LibreOffice install paths from Windows Registry if running on Windows."""
    if os.name != "nt":
        return []
    found: list[Path] = []
    try:
        import winreg

        reg_paths = [
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\LibreOffice\UNO\InstallPath"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\LibreOffice\UNO\InstallPath"),
        ]
        for hive, subkey in reg_paths:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    if val:
                        prog_dir = Path(str(val))
                        found.append(prog_dir / "soffice.com")
                        found.append(prog_dir / "soffice.exe")
            except OSError:
                continue
    except Exception:
        return []
    return found


def find_system_libreoffice(
    system_candidates: Sequence[str | Path] | None = None,
    use_path_lookup: bool = True,
) -> Path | None:
    """Stage 3: Searches standard Windows/POSIX system locations, Registry, and PATH."""
    candidates: list[Path] = []
    if system_candidates is not None:
        candidates.extend(Path(p) for p in system_candidates)
    else:
        for env_key in ("ProgramFiles", "ProgramFiles(x86)"):
            base = os.environ.get(env_key)
            if base:
                candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.com")
                candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
        candidates.extend(_registry_libreoffice_candidates())
        if os.name != "nt":
            candidates.extend(
                [
                    Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
                    Path("/usr/bin/soffice"),
                    Path("/usr/local/bin/soffice"),
                ]
            )
        if use_path_lookup:
            for exe_name in ("soffice.com", "soffice.exe", "soffice", "libreoffice"):
                which_hit = shutil.which(exe_name)
                if which_hit:
                    candidates.append(Path(which_hit))

    for cand in candidates:
        if not cand:
            continue
        if os.name == "nt" and is_link_or_junction(cand):
            continue
        if cand.is_file() and cand.name.lower() in ALLOWED_SOFFICE_NAMES:
            return prefer_soffice_com(cand.resolve())
    return None


def resolve_manual_soffice(raw_path: str | Path) -> Path | None:
    """Stage 4: Resolves a user-selected soffice binary or LibreOffice directory."""
    cleaned = str(raw_path or "").strip().strip("\"'")
    if not cleaned:
        return None
    target = Path(os.path.expandvars(os.path.expanduser(cleaned)))
    if has_link_or_junction_in_chain(target):
        return None
    if target.is_dir():
        for rel in (
            "soffice.com",
            "soffice.exe",
            "program/soffice.com",
            "program/soffice.exe",
            "App/libreoffice/program/soffice.com",
            "App/libreoffice/program/soffice.exe",
        ):
            sub = target / rel
            if has_link_or_junction_in_chain(sub, stop_at=target):
                continue
            if sub.is_file() and sub.name.lower() in ALLOWED_SOFFICE_NAMES:
                return prefer_soffice_com(sub.resolve())
        return None
    if target.is_file() and target.name.lower() in ALLOWED_SOFFICE_NAMES:
        return prefer_soffice_com(target.resolve())
    return None


def detect_libreoffice(
    app_root: Path | None = None,
    manual_path: str | Path | None = None,
    include_system: bool = True,
    system_candidates: Sequence[str | Path] | None = None,
) -> LibreOfficeDetection:
    """Runs the 4-stage LibreOffice discovery.

    Priority order:
      0. Explicit manual_path (Stage 4 override when set by user or PUB_RESCUE_SOFFICE)
      1. Portable folder-based installation inside app_root (runtime/libreoffice, LibreOfficePortable, ...)
      2. System installation (Program Files / Registry / PATH) when include_system=True
      3. Bundled offline installer in app_root/installer/LibreOffice*.msi|.exe (1-click install ready)
      4. Missing
    """
    raw_root = Path(app_root) if app_root is not None else None
    raw_root_blocked = raw_root is not None and has_link_or_junction_in_chain(raw_root)
    if raw_root_blocked:
        resolved_root = Path(os.path.abspath(os.fspath(raw_root)))
        bundled_installer = None
        portable_hit = None
    else:
        resolved_root = raw_root.resolve() if raw_root is not None else get_app_root()
        bundled_installer = find_bundled_installer(resolved_root)
        portable_hit = None

    effective_manual = manual_path
    if effective_manual is None:
        env_override = os.environ.get("PUB_RESCUE_SOFFICE", "").strip()
        if env_override:
            effective_manual = env_override

    if effective_manual:
        manual_hit = resolve_manual_soffice(effective_manual)
        if manual_hit is not None:
            return LibreOfficeDetection(
                tier="manual",
                status="ready",
                soffice_path=manual_hit,
                installer_path=bundled_installer,
                app_root=resolved_root,
                portable_profile_dir=_resolve_portable_profile_dir(manual_hit),
                detail=f"Manuell gewählt: {manual_hit}",
            )

    if not raw_root_blocked:
        portable_hit = find_portable_libreoffice(resolved_root)
    if portable_hit is not None:
        return LibreOfficeDetection(
            tier="portable",
            status="ready",
            soffice_path=portable_hit,
            installer_path=bundled_installer,
            app_root=resolved_root,
            portable_profile_dir=_resolve_portable_profile_dir(portable_hit),
            detail=f"Portable Laufzeitumgebung erkannt: {portable_hit}",
        )

    if include_system:
        system_hit = find_system_libreoffice(
            system_candidates=system_candidates,
            use_path_lookup=(system_candidates is None),
        )
        if system_hit is not None:
            return LibreOfficeDetection(
                tier="system",
                status="ready",
                soffice_path=system_hit,
                installer_path=bundled_installer,
                app_root=resolved_root,
                portable_profile_dir=None,
                detail=f"System-Installation erkannt: {system_hit}",
            )

    if bundled_installer is not None:
        return LibreOfficeDetection(
            tier="installer",
            status="installer_ready",
            soffice_path=None,
            installer_path=bundled_installer,
            app_root=resolved_root,
            portable_profile_dir=None,
            detail=f"Mitgelieferter Offline-Installer bereit: {bundled_installer.name}",
        )

    return LibreOfficeDetection(
        tier="missing",
        status="missing",
        soffice_path=None,
        installer_path=None,
        app_root=resolved_root,
        portable_profile_dir=None,
        detail="Kein LibreOffice gefunden (weder Portable noch System-Installation oder Installer).",
    )


def launch_bundled_installer(installer_path: str | Path) -> subprocess.Popen:
    """Starts the bundled LibreOffice MSI or PortableApps/EXE installer interactively."""
    raw = Path(installer_path)
    if has_link_or_junction_in_chain(raw):
        raise ValueError(f"Sicherheitsstopp: Installer-Pfad darf keinen Symlink/Junction nutzen: {raw}")
    target = raw.resolve()
    if not target.is_file():
        raise FileNotFoundError(f"Installer nicht gefunden: {target}")
    if not _is_allowed_bundled_installer_file(target):
        raise ValueError(f"Sicherheitsstopp: Unzulässige Installer-Datei: {target.name}")
    suffix = target.suffix.lower()
    if suffix == ".msi":
        msiexec = Path(os.environ.get("WINDIR", r"C:\Windows")) / "System32" / "msiexec.exe"
        cmd = [str(msiexec if msiexec.is_file() else "msiexec"), "/i", str(target)]
    else:
        cmd = [str(target)]
    return subprocess.Popen(cmd, cwd=str(target.parent))
