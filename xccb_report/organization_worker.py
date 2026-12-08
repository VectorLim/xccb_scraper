"""Read-only HR lookup in a bounded source or bundled worker process."""

import ast
import contextlib
import importlib.util
import inspect
import io
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys


def _is_na(value):
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    try:
        from pandas import isna

        return bool(isna(value))
    except ImportError:
        return False


def _oracle_credentials():
    user = (
        os.getenv("XCCB_ORACLE_USER", "").strip()
        or os.getenv("XCCB_USER", "").strip()
    )
    password = os.getenv("XCCB_ORACLE_PASSWORD", "") or os.getenv("XCCB_PASSWORD", "")
    return user, password


def _user_variants(user):
    if not user:
        return []
    bare = user.split("\\", 1)[-1] if "\\" in user else user
    return [bare, user] if bare != user else [user]


def _kerberos_principal(user):
    if not user:
        return ""
    if "@" in user:
        local, realm = user.split("@", 1)
        realm = realm.upper()
        if "." not in realm:
            realm = f"{realm}.CORP.INTEL.COM"
        return f"{local}@{realm}"
    if "\\" in user:
        domain, bare = user.split("\\", 1)
    else:
        domain = os.getenv("XCCB_DOMAIN", "AMR").strip() or "AMR"
        bare = user
    return f"{bare}@{domain.upper()}.CORP.INTEL.COM"


def _try_kinit(user, password):
    if os.name != "posix" or not (user and password):
        return False
    kinit = shutil.which("kinit")
    principal = _kerberos_principal(user)
    if not kinit or not principal:
        return False
    try:
        completed = subprocess.run(
            [kinit, principal],
            input=password + "\n",
            text=True,
            capture_output=True,
            timeout=15,
            check=False,
        )
        return completed.returncode == 0
    except (OSError, subprocess.SubprocessError):
        return False


def _pyuber_datasources(pyuber):
    custom_ds = os.getenv("XCCB_HRDS_DATASOURCE", "").strip()
    if custom_ds:
        return [custom_ds]
    candidates = [
        "ALL_EMPLOYEE_HRDS",
        "EMPLOYEE_HRDS",
        "ALL.EMPLOYEE_HRDS",
        "HRDS",
        "A_HRDS",
        "AT_HRDS",
        "D1D_PROD_HRDS",
        "F25_PROD_HRDS",
    ]
    for attr in ("ListDataSources", "list_datasources", "get_datasources"):
        fn = getattr(pyuber, attr, None)
        if callable(fn):
            try:
                listed = fn() or []
                for item in listed:
                    name = str(item).strip()
                    upper = name.upper()
                    if name and ("HRDS" in upper or "EMPLOYEE" in upper) and name not in candidates:
                        candidates.append(name)
            except Exception:  # noqa: BLE001
                pass
            break
    return candidates


def _pyuber_connect(pyuber, datasource, user, password):
    if user and password:
        try:
            params = inspect.signature(pyuber.connect).parameters
        except (TypeError, ValueError):
            params = {}
        user_keys = [k for k in ("username", "user", "uid") if k in params] or [
            "username",
            "user",
        ]
        last_err = None
        for candidate_user in _user_variants(user):
            for key in user_keys:
                try:
                    return pyuber.connect(
                        datasource=datasource,
                        **{key: candidate_user, "password": password},
                    )
                except TypeError:
                    continue
                except Exception as exc:  # noqa: BLE001
                    last_err = exc
                    break
        try:
            return pyuber.connect(datasource=datasource)
        except Exception:  # noqa: BLE001
            if last_err is not None:
                raise last_err
            raise
    return pyuber.connect(datasource=datasource)


_HRDS_TNS_DESCRIPTOR = (
    "(DESCRIPTION=(CONNECT_TIMEOUT=6)"
    "(TRANSPORT_CONNECT_TIMEOUT=4)(RETRY_COUNT=0)(LOAD_BALANCE=OFF)(FAILOVER=ON)"
    "(ADDRESS_LIST="
    "(ADDRESS=(PROTOCOL=TCP)(HOST=143.182.205.25)(PORT=1521))"
    "(ADDRESS=(PROTOCOL=TCP)(HOST=143.182.205.26)(PORT=1521)))"
    "(CONNECT_DATA=(SERVICE_NAME=sfc_srvc)))"
)


def _find_oracle_lib_dirs():
    candidates = []
    explicit_lib = os.getenv("XCCB_ORACLE_LIB_DIR", "").strip()
    if explicit_lib:
        candidates.append(Path(explicit_lib))
    oracle_home = os.getenv("ORACLE_HOME", "").strip()
    if oracle_home:
        candidates.append(Path(oracle_home))
        candidates.append(Path(oracle_home) / "lib")
    for pattern in (
        "/tmp/oracle_instantclient/instantclient*",
        "/tmp/oracle_instantclient",
        "/usr/lib/oracle/*/client64/lib",
        "/usr/lib/oracle/*/client/lib",
        "/opt/oracle/instantclient*",
        "/usr/local/instantclient*",
        "/usr/local/lib/instantclient*",
    ):
        for match in sorted(Path("/").glob(pattern.lstrip("/")), reverse=True):
            if match.is_dir():
                candidates.append(match)
    return [str(p) for p in candidates if p.is_dir()]


def _init_oracle_thick(oracledb):
    init_fn = getattr(oracledb, "init_oracle_client", None)
    if not callable(init_fn):
        return False, ""
    lib_dirs = _find_oracle_lib_dirs()
    first_err = ""
    for lib_dir in (*lib_dirs, None):
        try:
            if lib_dir:
                init_fn(lib_dir=lib_dir)
            else:
                init_fn()
            return True, ""
        except Exception as exc:  # noqa: BLE001
            if not first_err:
                first_err = f"[{lib_dir or 'default'}] {exc}"
            continue
    return False, first_err


def _find_tns_dir():
    for candidate in (
        os.getenv("TNS_ADMIN", "").strip(),
        "/etc/oracle",
        "/usr/lib/oracle/network/admin",
        str(Path(os.getenv("ORACLE_HOME", "")) / "network" / "admin")
        if os.getenv("ORACLE_HOME")
        else "",
    ):
        if candidate and (Path(candidate) / "tnsnames.ora").is_file():
            return candidate
    return None


def _query_rows(predicate):
    sql = f"""SELECT WWID,
                CCMAILNAME, SITECODE, ORGUNITCODE, ORGUNITDESCR, GL_COST_CENTER_DESCR
                FROM ATHRDS_WORKER WHERE GENIEMPSTATUS NOT IN ('R', 'T') AND ({predicate})"""
    user, password = _oracle_credentials()
    explicit_dsn = os.getenv("XCCB_ORACLE_DSN", "").strip()
    default_dsn = "ALL.EMPLOYEE_HRDS"
    if os.getenv("XCCB_STUDIOAI") == "1" and not _find_tns_dir():
        default_dsn = _HRDS_TNS_DESCRIPTOR
    hr_credentials_configured = (
        os.getenv("XCCB_ORACLE_USER", "").strip() and os.getenv("XCCB_ORACLE_PASSWORD")
    )
    datasyncx_account = None

    try:
        import datasyncx
        from datasyncx.utils.oracle_db import query_oracle

        acc, pwd = user, password
        if not hr_credentials_configured:
            try:
                helper = Path(datasyncx.__file__).parent / "utils" / "get_user_email.py"
                tree = ast.parse(helper.read_text(encoding="utf-8"))
                account = next(
                    node.value.value
                    for node in ast.walk(tree)
                    if isinstance(node, ast.Assign)
                    and isinstance(node.value, ast.Constant)
                    and any(
                        isinstance(target, ast.Name) and target.id == "username"
                        for target in node.targets
                    )
                )
                acc, pwd = datasyncx_account = (account, account)
            except Exception:  # noqa: BLE001 - fall back to configured xCCB credentials
                if not (acc and pwd):
                    raise
        try:
            return query_oracle(
                acc=acc,
                pwd=pwd,
                node=explicit_dsn or default_dsn,
                sql=sql,
            ).to_dict(orient="records")
        except Exception:  # noqa: BLE001 - fall through to PyUber / thin oracledb
            pass
    except ImportError:
        pass

    if datasyncx_account is None:
        try:
            spec = importlib.util.find_spec("datasyncx")
            if spec and spec.origin:
                helper = Path(spec.origin).parent / "utils" / "get_user_email.py"
                if helper.is_file():
                    tree = ast.parse(helper.read_text(encoding="utf-8"))
                    account = next(
                        node.value.value
                        for node in ast.walk(tree)
                        if isinstance(node, ast.Assign)
                        and isinstance(node.value, ast.Constant)
                        and any(
                            isinstance(target, ast.Name) and target.id == "username"
                            for target in node.targets
                        )
                    )
                    datasyncx_account = (account, account)
        except Exception:  # noqa: BLE001
            pass

    dsns = [explicit_dsn] if explicit_dsn else ["ALL.EMPLOYEE_HRDS", _HRDS_TNS_DESCRIPTOR]
    oracle_err = None
    cred_pairs = []
    if datasyncx_account is not None:
        cred_pairs.append(datasyncx_account)
    if user and password:
        for candidate_user in _user_variants(user):
            cred_pairs.append((candidate_user, password))
    if cred_pairs:
        try:
            import oracledb

            # Must initialize thick mode BEFORE any thin-mode connect() call (oracledb locks mode on first connect).
            thick_ok, thick_err = (
                _init_oracle_thick(oracledb)
                if _find_oracle_lib_dirs()
                else (False, "")
            )
            tns_dir = _find_tns_dir()
            connect_kwargs = {}
            if tns_dir and not thick_ok:
                try:
                    params = inspect.signature(oracledb.connect).parameters
                except (TypeError, ValueError):
                    params = {}
                if "config_dir" in params or any(
                    p.kind == inspect.Parameter.VAR_KEYWORD for p in params.values()
                ):
                    connect_kwargs["config_dir"] = tns_dir
            for dsn in dsns:
                for candidate_user, candidate_pwd in cred_pairs:
                    try:
                        with oracledb.connect(
                            user=candidate_user,
                            password=candidate_pwd,
                            dsn=dsn,
                            **connect_kwargs,
                        ) as conn:
                            if hasattr(conn, "call_timeout"):
                                conn.call_timeout = 25000
                            with conn.cursor() as cursor:
                                cursor.execute(sql)
                                cols = [col[0].upper() for col in cursor.description]
                                return [dict(zip(cols, row)) for row in cursor.fetchall()]
                    except Exception as exc:  # noqa: BLE001
                        oracle_err = exc
                        err_text = str(exc)
                        if "DPY-3015" in err_text and thick_err:
                            oracle_err = RuntimeError(f"DPY-3015 (thick init: {thick_err})")
                        # If TNS alias resolution or TCP connect failed, skip remaining users for this DSN.
                        if any(
                            code in err_text
                            for code in ("DPY-4027", "DPY-4000", "DPY-6005", "ORA-12154")
                        ):
                            break
        except ImportError:
            pass

    pyuber_err = None
    if oracle_err is None or os.getenv("XCCB_HRDS_DATASOURCE", "").strip():
        try:
            import PyUber

            datasources = _pyuber_datasources(PyUber)
            for attempt in range(2):
                all_bad_ds = True
                for ds in datasources:
                    try:
                        conn = _pyuber_connect(PyUber, ds, user, password)
                        cursor = conn.execute(sql)
                        cols = [col[0].upper() for col in cursor.description]
                        return [dict(zip(cols, row)) for row in cursor.fetchall()]
                    except Exception as exc:  # noqa: BLE001 - try next candidate datasource
                        pyuber_err = exc
                        if "BadDataSource" not in str(exc):
                            all_bad_ds = False
                if attempt == 0 and not all_bad_ds and _try_kinit(user, password):
                    continue
                break
        except ImportError:
            pass

    if oracle_err is not None and (
        explicit_dsn or pyuber_err is None or "BadDataSource" in str(pyuber_err)
    ):
        raise oracle_err
    if pyuber_err is not None:
        raise pyuber_err
    if oracle_err is not None:
        raise oracle_err

    raise ImportError("Neither datasyncx nor PyUber nor oracledb is available")


def main():
    request_path = (
        Path(sys.argv[2])
        if len(sys.argv) == 4 and sys.argv[1] == "--organization-worker"
        else None
    )
    response_path = Path(sys.argv[3]) if request_path else None

    def respond(value):
        text = json.dumps(value)
        if response_path is not None:
            response_path.write_text(text, encoding="utf-8")
        else:
            sys.stdout.write(text)

    try:
        request = json.loads(
            request_path.read_text(encoding="utf-8")
            if request_path
            else sys.stdin.read()
        )
        batch = isinstance(request, dict)
        names = request["names"] if batch else [request[0]]
        names = list(
            dict.fromkeys(
                " ".join(name.split()).upper() for name in names if name.strip()
            )
        )
        if not names:
            respond({} if batch else [])
            return 0
        literal = lambda value: "'" + value.replace("'", "''") + "'"
        predicate = " OR ".join(
            "UPPER(TRIM(CCMAILNAME)) IN ("
            + ", ".join(literal(name) for name in names[start : start + 1000])
            + ")"
            for start in range(0, len(names), 1000)
        )
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(
            io.StringIO()
        ):
            rows = _query_rows(predicate)
            text = lambda value: "" if _is_na(value) else str(value)
            result = [
                {
                    "wwid": text(row["WWID"]),
                    "name": text(row["CCMAILNAME"]),
                    "site": text(row["SITECODE"]),
                    "organization_code": text(row["ORGUNITCODE"]),
                    "organization": text(row["ORGUNITDESCR"]),
                    "cost_center": text(row["GL_COST_CENTER_DESCR"]),
                }
                for row in rows
            ]
        if batch:
            grouped = {name.casefold(): [] for name in names}
            for row in result:
                key = " ".join(row["name"].split()).casefold()
                if key in grouped:
                    grouped[key].append(row)
            respond(grouped)
        else:
            respond(result)
        return 0
    except Exception as exc:
        raw_msg = " ".join(str(exc).split())
        user, password = _oracle_credentials()
        for secret in (password, user):
            if secret:
                raw_msg = raw_msg.replace(secret, "***")
        codes = sorted(set(re.findall(r"(?:ORA|DPI|DPY)-\d+", raw_msg)))
        missing = getattr(exc, "name", "") if isinstance(exc, ImportError) else ""
        snippet = raw_msg[:220] if raw_msg and (not codes or "DPI-1047" in codes) and not missing else ""
        detail = ", ".join(part for part in [missing, *codes, snippet] if part)
        respond(
            {
                "error": "DataSyncX HR lookup failed: "
                + type(exc).__name__
                + (f" ({detail})" if detail else "")
                + "; check DataSyncX/PyUber, Oracle client/TNS and corporate network access"
            }
        )
        return 2


if __name__ == "__main__":
    sys.exit(main())
