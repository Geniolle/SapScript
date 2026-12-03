from __future__ import annotations

from typing import Any

from sap_agent.safety import SafetyGuard
from sap_rfc._rfc_common import (
    build_connection_params_for,
    find_project_root,
    load_project_env,
    parse_rfc_table_rows,
)

from .models import SapEnvironment, SystemInfo

# Explicit read-only whitelist of RFC functions and tables for diagnostics.
DIAGNOSTIC_RFC_FUNCTIONS: tuple[str, ...] = (
    "RFC_PING",
    "RFC_SYSTEM_INFO",
    "RFC_READ_TABLE",
    "RPY_PROGRAM_READ",
    "TH_GET_VIRT_HOST_DATA",
    "SUSR_USER_AUTH_FOR_OBJ_GET",
)

DIAGNOSTIC_RFC_TABLES: tuple[str, ...] = (
    "CVERS",
    "ICFSERVICE",
    "T100",
    "TADIR",
    "TRDIR",
    "TFDIR",
    "TMDIR",
    "SEOCLASS",
    "BALHDR",
    "SNAP",
    "TBTCO",
    "TBTCP",
    "VBHDR",
    "VBERROR",
    "ARFCSSTATE",
    "TRFCQOUT",
    "TRFCQIN",
    "DD02L",
    "DD03L",
    "USR02",
    "AGR_USERS",
    "UST04",
)


def _to_base36(num: int) -> str:
    chars = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    if num <= 0:
        return "000"
    out = ""
    while num > 0:
        out = chars[num % 36] + out
        num //= 36
    return out.zfill(3)


class SapRfcDiagnosticsClient:
    """Read-only RFC diagnostics adapter reusing SapScript's existing RFC layer."""

    def __init__(
        self,
        environment: str | SapEnvironment,
        *,
        connection: Any | None = None,
    ) -> None:
        self.environment = (
            environment if isinstance(environment, SapEnvironment) else SapEnvironment.parse(environment)
        )
        self._injected_connection = connection
        self._connection: Any | None = connection
        self._params: dict[str, str] = {}
        self.guard = SafetyGuard.build(
            allow_write_operations=False,
            allowed_functions=DIAGNOSTIC_RFC_FUNCTIONS,
            allowed_tables=DIAGNOSTIC_RFC_TABLES,
        )

    def _ensure_connection(self) -> Any:
        if self._connection is not None:
            return self._connection
        load_project_env(find_project_root())
        self._params = build_connection_params_for(self.environment.value)
        import pyrfc  # type: ignore

        self._connection = pyrfc.Connection(**self._params)
        return self._connection

    def close(self) -> None:
        if self._connection is not None and self._injected_connection is None:
            try:
                self._connection.close()
            finally:
                self._connection = None

    def __enter__(self) -> "SapRfcDiagnosticsClient":
        self._ensure_connection()
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        self.close()

    def _call(self, func_name: str, **kwargs: Any) -> dict[str, Any]:
        self.guard.assert_function_allowed(func_name)
        conn = self._ensure_connection()
        return dict(conn.call(func_name, **kwargs) or {})

    def _read_table(
        self,
        table_name: str,
        fields: list[str],
        options: list[str],
        *,
        rowcount: int = 50,
    ) -> list[dict[str, str]]:
        self.guard.assert_table_allowed(table_name)
        self.guard.assert_function_allowed("RFC_READ_TABLE")
        conn = self._ensure_connection()
        try:
            res = conn.call(
                "RFC_READ_TABLE",
                QUERY_TABLE=table_name,
                DELIMITER="|",
                FIELDS=[{"FIELDNAME": f} for f in fields],
                OPTIONS=[{"TEXT": o} for o in options],
                ROWCOUNT=rowcount,
            )
        except Exception as exc:
            if "TABLE_WITHOUT_DATA" in str(exc):
                return []
            raise
        raw_rows = parse_rfc_table_rows(dict(res or {}), expected_columns=len(fields))
        return [{fields[i]: row[i] for i in range(len(fields))} for row in raw_rows]

    def get_system_info(self) -> SystemInfo:
        sysinfo_raw = self._call("RFC_SYSTEM_INFO").get("RFCSI_EXPORT", {})
        info = SystemInfo(
            environment=self.environment.value,
            sysid=str(sysinfo_raw.get("RFCSYSID", "")).strip(),
            client=self._params.get("client", ""),
            sap_release=str(sysinfo_raw.get("RFCSAPRL", "")).strip(),
            db_system=str(sysinfo_raw.get("RFCDBSYS", "")).strip(),
            os_type=str(sysinfo_raw.get("RFCOPSYS", "")).strip(),
            host=str(sysinfo_raw.get("RFCHOST", "")).strip(),
            user=self._params.get("user", ""),
        )
        cvers = self._read_table(
            "CVERS",
            ["COMPONENT", "RELEASE", "EXTRELEASE"],
            ["COMPONENT = 'SAP_BASIS' OR COMPONENT = 'S4CORE'"],
            rowcount=10,
        )
        for row in cvers:
            comp = row["COMPONENT"].upper()
            if comp == "SAP_BASIS":
                info.sap_basis_release = row["RELEASE"]
                info.sap_basis_sp = row["EXTRELEASE"]
            elif comp == "S4CORE":
                info.s4core_release = row["RELEASE"]
                info.s4core_sp = row["EXTRELEASE"]

        for proto_id, attr_prefix in ((1, "http"), (2, "https")):
            try:
                vh = self._call("TH_GET_VIRT_HOST_DATA", PROTOCOL=proto_id, VIRT_IDX=0, LOCAL=1)
                setattr(info, f"{attr_prefix}_host", str(vh.get("HOSTNAME", "")).strip())
                setattr(info, f"{attr_prefix}_port", str(vh.get("PORT", "")).strip())
            except Exception:
                pass
        return info

    def check_user_authorizations(self, username: str | None = None) -> dict[str, Any]:
        target_user = (username or self._params.get("user", "")).strip().upper()
        results: dict[str, Any] = {"user": target_user, "objects": {}}
        for obj in ("S_ADT_RES", "S_DEVELOP", "S_DEBUG", "S_RFC"):
            try:
                res = self._call("SUSR_USER_AUTH_FOR_OBJ_GET", USER_NAME=target_user, SEL_OBJECT=obj)
                values = res.get("VALUES", []) or []
                summary: dict[str, Any] = {"authorized": bool(values), "entry_count": len(values)}
                if obj == "S_DEVELOP":
                    has_debug_display = False
                    has_debug_change = False
                    by_auth: dict[str, list[tuple[str, str]]] = {}
                    for item in values:
                        by_auth.setdefault(str(item.get("AUTH", "")), []).append(
                            (str(item.get("FIELD", "")), str(item.get("VON", "")))
                        )
                    for items in by_auth.values():
                        objtypes = {v for k, v in items if k == "OBJTYPE"}
                        actvts = {v for k, v in items if k == "ACTVT"}
                        if "DEBUG" in objtypes or "*" in objtypes:
                            if "03" in actvts or "*" in actvts:
                                has_debug_display = True
                            if "02" in actvts or "*" in actvts:
                                has_debug_change = True
                    summary["debug_display_03"] = has_debug_display
                    summary["debug_change_02"] = has_debug_change
                results["objects"][obj] = summary
            except Exception as exc:
                note = str(exc)
                if obj == "S_DEBUG" and ("128" in note or "INTERNAL_ERROR" in note):
                    results["objects"][obj] = {
                        "applicable": False,
                        "note": "S_DEBUG não existe como objeto standard em SAP_BASIS 758; debugging usa S_DEVELOP (OBJTYPE=DEBUG).",
                    }
                else:
                    results["objects"][obj] = {"authorized": False, "error": note}
        return results

    def read_abap_source(
        self,
        object_name: str,
        *,
        object_type: str = "PROG",
        method_name: str | None = None,
    ) -> dict[str, Any]:
        obj_upper = object_name.strip().upper()
        otype = object_type.strip().upper()
        program_name = obj_upper

        if otype == "FUNC":
            rows = self._read_table("TFDIR", ["FUNCNAME", "PNAME", "INCLUDE"], [f"FUNCNAME = '{obj_upper}'"], rowcount=1)
            if not rows:
                return {"found": False, "object_name": obj_upper, "object_type": otype, "lines": []}
            pname = rows[0]["PNAME"]  # e.g. SAPLZFI_DOC_INTERCOMPANY_RV
            inc_num = rows[0]["INCLUDE"]  # e.g. 02
            if pname.startswith("SAPL"):
                program_name = f"L{pname[4:]}U{inc_num}"
            else:
                program_name = pname
        elif otype == "CLAS" and method_name:
            m_upper = method_name.strip().upper()
            rows = self._read_table(
                "TMDIR",
                ["METHODNAME", "METHODINDX"],
                [f"CLASSNAME = '{obj_upper}' AND METHODNAME = '{m_upper}'"],
                rowcount=1,
            )
            if not rows:
                return {"found": False, "object_name": f"{obj_upper}=>{m_upper}", "object_type": otype, "lines": []}
            program_name = obj_upper.ljust(30, "=") + "CM" + _to_base36(int(rows[0]["METHODINDX"]))

        res = self._call("RPY_PROGRAM_READ", PROGRAM_NAME=program_name, WITH_INCLUDELIST="X", ONLY_SOURCE="X")
        lines = [str(row.get("LINE", "")) for row in res.get("SOURCE_EXTENDED", []) or []]
        return {
            "found": bool(lines),
            "object_name": obj_upper,
            "object_type": otype,
            "resolved_program": program_name,
            "line_count": len(lines),
            "lines": lines,
        }

    def search_abap_objects(self, pattern: str, *, object_type: str | None = None, limit: int = 50) -> list[dict[str, str]]:
        sql_pattern = pattern.strip().upper().replace("*", "%")
        opts = [f"OBJ_NAME LIKE '{sql_pattern}'"]
        if object_type:
            opts.append(f"AND OBJECT = '{object_type.strip().upper()}'")
        return self._read_table("TADIR", ["PGMID", "OBJECT", "OBJ_NAME", "DEVCLASS", "AUTHOR"], opts, rowcount=limit)

    def get_error_message(self, message_class: str, message_number: str, *, language: str = "P") -> list[dict[str, str]]:
        m_cls = message_class.strip().upper()
        m_num = str(message_number).strip().zfill(3)
        lang = language.strip().upper()[:1] or "P"
        rows = self._read_table(
            "T100",
            ["SPRSL", "ARBGB", "MSGNR", "TEXT"],
            [f"ARBGB = '{m_cls}' AND MSGNR = '{m_num}' AND SPRSL = '{lang}'"],
            rowcount=5,
        )
        if not rows and lang != "E":
            rows = self._read_table(
                "T100",
                ["SPRSL", "ARBGB", "MSGNR", "TEXT"],
                [f"ARBGB = '{m_cls}' AND MSGNR = '{m_num}' AND SPRSL = 'E'"],
                rowcount=5,
            )
        return rows

    def read_application_log(
        self,
        *,
        log_object: str = "",
        subobject: str = "",
        date_from: str = "",
        user: str = "",
        limit: int = 25,
    ) -> list[dict[str, str]]:
        opts: list[str] = []
        if log_object:
            opts.append(f"OBJECT = '{log_object.strip().upper()}'")
        if subobject:
            opts.append(("AND " if opts else "") + f"SUBOBJECT = '{subobject.strip().upper()}'")
        if date_from:
            opts.append(("AND " if opts else "") + f"ALDATE >= '{date_from.strip()}'")
        if user:
            opts.append(("AND " if opts else "") + f"ALUSER = '{user.strip().upper()}'")
        return self._read_table(
            "BALHDR",
            ["LOGNUMBER", "OBJECT", "SUBOBJECT", "EXTNUMBER", "ALDATE", "ALTIME", "ALUSER", "MSG_CNT_AL", "MSG_CNT_E"],
            opts,
            rowcount=limit,
        )

    def read_short_dump(
        self,
        *,
        date_from: str = "",
        user: str = "",
        limit: int = 20,
    ) -> list[dict[str, str]]:
        opts = ["SEQNO = '000'"]
        if date_from:
            opts.append(f"AND DATUM >= '{date_from.strip()}'")
        if user:
            opts.append(f"AND UNAME = '{user.strip().upper()}'")
        return self._read_table(
            "SNAP",
            ["DATUM", "UZEIT", "AHOST", "UNAME", "MANDT", "MODNO", "FLIST"],
            opts,
            rowcount=limit,
        )

    def get_background_job(
        self,
        *,
        jobname: str = "",
        status: str = "",
        date_from: str = "",
        limit: int = 25,
    ) -> list[dict[str, str]]:
        opts: list[str] = []
        if jobname:
            sql_name = jobname.strip().upper().replace("*", "%")
            opts.append(f"JOBNAME LIKE '{sql_name}'")
        if status:
            opts.append(("AND " if opts else "") + f"STATUS = '{status.strip().upper()}'")
        if date_from:
            opts.append(("AND " if opts else "") + f"SDLSTRTDT >= '{date_from.strip()}'")
        return self._read_table(
            "TBTCO",
            ["JOBNAME", "JOBCOUNT", "SDLUNAME", "SDLSTRTDT", "SDLSTRTTM", "STRTDATE", "STRTTIME", "ENDDATE", "ENDTIME", "STATUS"],
            opts,
            rowcount=limit,
        )

    def read_update_errors(self, *, limit: int = 20) -> list[dict[str, str]]:
        return self._read_table("VBERROR", ["VBKEY", "VBSTATE", "VBMODCNT", "VBERRNO", "VBMESGID", "VBMESGNO"], [], rowcount=limit)

    def read_trfc_errors(self, *, limit: int = 20) -> list[dict[str, str]]:
        return self._read_table(
            "ARFCSSTATE",
            ["ARFCIPID", "ARFCPID", "ARFCTIME", "ARFCFNAM", "ARFCUSER", "ARFCSTATE", "ARFCMSG"],
            ["ARFCSTATE <> 'EXECUTED'"],
            rowcount=limit,
        )

    def read_ddic_table(self, table_name: str, *, limit: int = 100) -> list[dict[str, str]]:
        t_upper = table_name.strip().upper()
        return self._read_table(
            "DD03L",
            ["TABNAME", "FIELDNAME", "POSITION", "KEYFLAG", "DATATYPE", "LENG", "ROLLNAME"],
            [f"TABNAME = '{t_upper}' AND AS4LOCAL = 'A'"],
            rowcount=limit,
        )
