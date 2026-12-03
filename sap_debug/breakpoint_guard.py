from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from .security import SapSecurityError


class BreakpointInterferenceError(SapSecurityError):
    """Raised immediately when unexpected breakpoint interference or foreign deletion is detected."""


@dataclass(frozen=True)
class BreakpointSnapshot:
    """Immutable snapshot of breakpoint IDs observed at a point in time."""

    scope: str
    debugging_mode: str
    request_user: str
    terminal_id: str
    breakpoint_ids: frozenset[str] = field(default_factory=frozenset)


class BreakpointSafetyController:
    """Protects pre-existing breakpoints against destructive synchronization in SAP_BASIS 758.

    Empirical finding in S4Q (SAP_BASIS 758 SP02):
    `POST /sap/bc/adt/debugger/breakpoints` with `syncScope mode="full"` and
    `debuggingMode="user"` overwrites ALL external breakpoints of `requestUser`,
    even across different `terminalId` and `ideId` values.

    This controller enforces:
    1. Destructive `syncScope mode="full"` on `debuggingMode="user"` is BLOCKED by default
       unless `isolated_technical_user=True` (dedicated technical SAP user never shared
       with human Eclipse/SAP GUI consultants).
    2. Captures initial snapshot and tracks tool-owned vs. foreign breakpoints.
    3. Compares before/after snapshots and raises `BreakpointInterferenceError` on any
       unexpected disappearance or modification of foreign breakpoints.
    4. Blocks removal of any breakpoint not owned by this tool.
    """

    def __init__(
        self,
        *,
        isolated_technical_user: bool = False,
        dedicated_technical_users: set[str] | None = None,
        allow_terminal_mode: bool = True,
    ) -> None:
        self.isolated_technical_user = isolated_technical_user
        self.dedicated_technical_users = {u.strip().upper() for u in (dedicated_technical_users or set()) if u.strip()}
        self.allow_terminal_mode = allow_terminal_mode
        self._initial_snapshot: BreakpointSnapshot | None = None
        self._owned_ids: set[str] = set()
        self._foreign_ids: set[str] = set()
        self._foreign_uris: set[str] = set()

    @property
    def initial_snapshot(self) -> BreakpointSnapshot | None:
        return self._initial_snapshot

    @property
    def owned_ids(self) -> set[str]:
        return set(self._owned_ids)

    @property
    def foreign_ids(self) -> set[str]:
        return set(self._foreign_ids)

    def record_initial_snapshot(
        self,
        *,
        scope: str,
        debugging_mode: str,
        request_user: str,
        terminal_id: str,
        existing_breakpoint_ids: set[str] | list[str],
    ) -> BreakpointSnapshot:
        ids = frozenset(str(x) for x in existing_breakpoint_ids if x)
        snap = BreakpointSnapshot(
            scope=scope,
            debugging_mode=debugging_mode,
            request_user=request_user.strip().upper(),
            terminal_id=terminal_id,
            breakpoint_ids=ids,
        )
        self._initial_snapshot = snap
        self._foreign_ids = set(ids) - self._owned_ids
        return snap

    def record_foreign_uris(self, uris: set[str] | list[str]) -> None:
        """Record object URIs that already hold pre-existing consultant breakpoints."""
        self._foreign_uris = {u.split("#")[0].strip().lower() for u in uris if u}

    def is_user_isolated(self, request_user: str) -> bool:
        user_upper = request_user.strip().upper()
        if self.isolated_technical_user:
            return True
        return bool(user_upper and user_upper in self.dedicated_technical_users)

    def assert_sync_allowed(
        self,
        *,
        sync_mode: str,
        debugging_mode: str,
        request_user: str,
        payload_breakpoint_ids: set[str] | None = None,
        target_uri: str | None = None,
    ) -> None:
        s_mode = sync_mode.strip().lower()
        d_mode = debugging_mode.strip().lower()
        user_upper = request_user.strip().upper()

        if d_mode == "terminal":
            if not self.allow_terminal_mode:
                raise BreakpointInterferenceError("debuggingMode='terminal' is disabled by policy.")
            return

        if d_mode == "user" and s_mode == "partial":
            if target_uri:
                norm_uri = target_uri.split("#")[0].strip().lower()
                if norm_uri in self._foreign_uris:
                    raise BreakpointInterferenceError(
                        f"Blocked partial sync on '{norm_uri}' for user '{user_upper}': "
                        "pre-existing consultant breakpoint detected on the same object URI."
                    )
            return

        if d_mode == "user" and s_mode == "full":
            if not self.is_user_isolated(user_upper):
                raise BreakpointInterferenceError(
                    f"Blocked destructive syncScope mode='full' on shared SAP user '{user_upper}'. "
                    "In SAP_BASIS 758, mode='full' with debuggingMode='user' overwrites pre-existing "
                    "external breakpoints across terminals. Use a dedicated technical SAP user "
                    "(isolated_technical_user=True / dedicated_technical_users) or validated terminal mode."
                )
            # Even on an isolated technical user, ensure foreign pre-existing BPs (if any) are not silently dropped
            if self._foreign_ids:
                present = payload_breakpoint_ids or set()
                missing_foreign = self._foreign_ids - present
                if missing_foreign:
                    raise BreakpointInterferenceError(
                        f"Sync payload would drop {len(missing_foreign)} pre-existing foreign breakpoint(s): "
                        f"{sorted(missing_foreign)}."
                    )

    def register_owned(self, breakpoint_id: str) -> None:
        if breakpoint_id:
            self._owned_ids.add(breakpoint_id)

    def assert_removal_allowed(self, breakpoint_id: str) -> None:
        if not breakpoint_id or breakpoint_id in self._foreign_ids or breakpoint_id not in self._owned_ids:
            raise BreakpointInterferenceError(
                f"Blocked attempt to remove foreign or unowned breakpoint '{breakpoint_id}'."
            )

    def unregister_owned(self, breakpoint_id: str) -> None:
        self._owned_ids.discard(breakpoint_id)

    def verify_post_sync_integrity(
        self,
        *,
        after_breakpoint_ids: set[str] | list[str],
        expected_added_id: str | None = None,
    ) -> dict[str, Any]:
        after_set = {str(x) for x in after_breakpoint_ids if x}
        missing_foreign = self._foreign_ids - after_set
        if missing_foreign:
            raise BreakpointInterferenceError(
                f"Interference detected! Foreign pre-existing breakpoint(s) disappeared after sync: "
                f"{sorted(missing_foreign)}. Investigation must halt immediately."
            )
        missing_owned = (self._owned_ids - after_set)
        if expected_added_id and expected_added_id not in after_set:
            raise BreakpointInterferenceError(
                f"Expected newly created breakpoint '{expected_added_id}' not present in post-sync state."
            )
        return {
            "integrity_ok": True,
            "foreign_preserved_count": len(self._foreign_ids),
            "owned_active_count": len(self._owned_ids & after_set),
            "missing_owned": sorted(missing_owned),
        }
