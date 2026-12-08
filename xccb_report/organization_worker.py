"""Read-only HR lookup in a bounded source or bundled worker process."""

import ast
import contextlib
import inspect
import io
import json
import math
import os
from pathlib import Path
import re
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


def _query_rows(predicate):
    sql = f"""SELECT WWID,
                CCMAILNAME, SITECODE, ORGUNITCODE, ORGUNITDESCR, GL_COST_CENTER_DESCR
                FROM ATHRDS_WORKER WHERE GENIEMPSTATUS NOT IN ('R', 'T') AND ({predicate})"""
    user, password = _oracle_credentials()

    try:
        import datasyncx
        from datasyncx.utils.oracle_db import query_oracle

        acc, pwd = user, password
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
            acc, pwd = account, account
        except Exception:  # noqa: BLE001 - fall back to configured XCCB/Oracle credentials
            if not (acc and pwd):
                raise
        return query_oracle(
            acc=acc,
            pwd=pwd,
            node="ALL.EMPLOYEE_HRDS",
            sql=sql,
        ).to_dict(orient="records")
    except ImportError:
        pass

    pyuber_err = None
    try:
        import PyUber

        custom_ds = os.getenv("XCCB_HRDS_DATASOURCE", "").strip()
        datasources = (
            [custom_ds]
            if custom_ds
            else ["ALL_EMPLOYEE_HRDS", "EMPLOYEE_HRDS", "ALL.EMPLOYEE_HRDS", "HRDS"]
        )
        for ds in datasources:
            try:
                conn = _pyuber_connect(PyUber, ds, user, password)
                cursor = conn.execute(sql)
                cols = [col[0].upper() for col in cursor.description]
                return [dict(zip(cols, row)) for row in cursor.fetchall()]
            except Exception as exc:  # noqa: BLE001 - try next candidate datasource
                pyuber_err = exc
    except ImportError:
        pass

    explicit_dsn = os.getenv("XCCB_ORACLE_DSN", "").strip()
    dsn = explicit_dsn or "ALL.EMPLOYEE_HRDS"
    oracle_err = None
    if user and password:
        try:
            import oracledb

            for candidate_user in _user_variants(user):
                try:
                    with oracledb.connect(
                        user=candidate_user, password=password, dsn=dsn
                    ) as conn:
                        with conn.cursor() as cursor:
                            cursor.execute(sql)
                            cols = [col[0].upper() for col in cursor.description]
                            return [dict(zip(cols, row)) for row in cursor.fetchall()]
                except Exception as exc:  # noqa: BLE001
                    oracle_err = exc
        except ImportError:
            pass

    if explicit_dsn and oracle_err is not None:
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
            "REGEXP_REPLACE(UPPER(TRIM(CCMAILNAME)), '[[:space:]]+', ' ') IN ("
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
        codes = sorted(set(re.findall(r"(?:ORA|DPI|DPY)-\d+", str(exc))))
        missing = getattr(exc, "name", "") if isinstance(exc, ImportError) else ""
        detail = ", ".join(part for part in [missing, *codes] if part)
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
