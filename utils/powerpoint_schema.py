"""Bounded local Office 2019 schema validation for PowerPoint packages."""
import json
import os
from pathlib import Path
import shutil
import subprocess
from tempfile import TemporaryDirectory
from threading import BoundedSemaphore

from utils.file_limits import check_office

_SLOT = BoundedSemaphore(1)
_DOTNET = Path("/opt/dotnet/dotnet")
_VALIDATOR = Path("/opt/office-validator/OfficeValidator.dll")


def _runtime():
    if _VALIDATOR.is_file() and _DOTNET.is_file():
        return str(_DOTNET), _VALIDATOR
    local = Path(__file__).resolve().parents[1] / "office-validator/bin/Release/net10.0/publish/OfficeValidator.dll"
    binary = shutil.which("dotnet")
    if binary and local.is_file():
        return binary, local
    return None


def validate_schema(source):
    from utils.pdf_inspection import worker_command

    result = {"target": "Office2019", "status": "unavailable"}
    runtime = _runtime()
    if not runtime:
        return dict(result, reason="validator_missing")
    if not _SLOT.acquire(timeout=10):
        return dict(result, reason="validator_busy")
    try:
        # Only pass a local file, never a URL, user filename or request environment.
        check_office(source, "pptx")
        with TemporaryDirectory(prefix="genfiles-schema-") as directory:
            root = Path(directory)
            path = root / "input.pptx"
            path.write_bytes(source.getvalue())
            binary, validator = runtime
            env = {"HOME": directory, "TMPDIR": directory, "PATH": os.defpath}
            if os.name == "nt":
                env.update(SystemRoot=os.environ["SystemRoot"], TEMP=directory, TMP=directory)
            command, env = worker_command([binary, str(validator), str(path)], root, env)
            env.update(DOTNET_EnableDiagnostics="0", DOTNET_GCHeapHardLimit="10000000",
                       DOTNET_CLI_TELEMETRY_OPTOUT="1")
            process = subprocess.run(command, cwd=root, env=env, check=True, timeout=15,
                                     stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
            data = json.loads(process.stdout)
            count = data["error_count"]
            return dict(result, status="invalid" if count else "valid", error_count=count,
                        truncated=data["truncated"], issues=data["issues"])
    except subprocess.TimeoutExpired:
        return dict(result, reason="validator_timeout")
    except (OSError, ValueError, TypeError, KeyError, subprocess.SubprocessError):
        return dict(result, reason="validation_failed")
    finally:
        _SLOT.release()


def attach_schema(report, source):
    schema = report["schema"] = validate_schema(source)
    if schema["status"] == "invalid":
        report.setdefault("warnings", []).append({"code": "office_schema_invalid",
                                                "error_count": schema["error_count"]})
    elif schema["status"] == "unavailable":
        report.setdefault("unverified", []).append("office_schema_unavailable")
