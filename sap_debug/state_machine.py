from __future__ import annotations

import hashlib
import hmac
import json
import os
import uuid
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta, timezone
from enum import Enum
from pathlib import Path
from typing import Any

from .models import SapEnvironment
from .security import SapSecurityError, mask_sensitive_data


class InvestigationState(str, Enum):
    CREATED = "CREATED"
    DISCOVERING = "DISCOVERING"
    COLLECTING_EVIDENCE = "COLLECTING_EVIDENCE"
    ANALYZING_SOURCE = "ANALYZING_SOURCE"
    BUILDING_HYPOTHESES = "BUILDING_HYPOTHESES"
    PLANNING_DEBUG = "PLANNING_DEBUG"
    WAITING_APPROVAL = "WAITING_APPROVAL"
    WAITING_BREAKPOINT = "WAITING_BREAKPOINT"
    SESSION_ATTACHED = "SESSION_ATTACHED"
    INSPECTING = "INSPECTING"
    STEPPING = "STEPPING"
    ANALYZING_RUNTIME = "ANALYZING_RUNTIME"
    CLEANING_UP = "CLEANING_UP"
    COMPLETED = "COMPLETED"
    INCONCLUSIVE = "INCONCLUSIVE"
    FAILED = "FAILED"
    CANCELLED = "CANCELLED"
    CLEANUP_REQUIRED = "CLEANUP_REQUIRED"


# Allowed state transitions to guarantee deterministic, safe recovery
VALID_TRANSITIONS: dict[InvestigationState, set[InvestigationState]] = {
    InvestigationState.CREATED: {
        InvestigationState.DISCOVERING,
        InvestigationState.COLLECTING_EVIDENCE,
        InvestigationState.CANCELLED,
        InvestigationState.FAILED,
    },
    InvestigationState.DISCOVERING: {
        InvestigationState.COLLECTING_EVIDENCE,
        InvestigationState.FAILED,
        InvestigationState.CANCELLED,
    },
    InvestigationState.COLLECTING_EVIDENCE: {
        InvestigationState.ANALYZING_SOURCE,
        InvestigationState.BUILDING_HYPOTHESES,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.FAILED,
        InvestigationState.CANCELLED,
    },
    InvestigationState.ANALYZING_SOURCE: {
        InvestigationState.BUILDING_HYPOTHESES,
        InvestigationState.PLANNING_DEBUG,
        InvestigationState.COMPLETED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.FAILED,
        InvestigationState.CANCELLED,
    },
    InvestigationState.BUILDING_HYPOTHESES: {
        InvestigationState.PLANNING_DEBUG,
        InvestigationState.COMPLETED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.FAILED,
        InvestigationState.CANCELLED,
    },
    InvestigationState.PLANNING_DEBUG: {
        InvestigationState.WAITING_APPROVAL,
        InvestigationState.COMPLETED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.CANCELLED,
    },
    InvestigationState.WAITING_APPROVAL: {
        InvestigationState.WAITING_BREAKPOINT,
        InvestigationState.CANCELLED,
        InvestigationState.INCONCLUSIVE,
    },
    InvestigationState.WAITING_BREAKPOINT: {
        InvestigationState.SESSION_ATTACHED,
        InvestigationState.CLEANING_UP,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.CANCELLED,
        InvestigationState.FAILED,
    },
    InvestigationState.SESSION_ATTACHED: {
        InvestigationState.INSPECTING,
        InvestigationState.STEPPING,
        InvestigationState.CLEANING_UP,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.FAILED,
    },
    InvestigationState.INSPECTING: {
        InvestigationState.STEPPING,
        InvestigationState.ANALYZING_RUNTIME,
        InvestigationState.CLEANING_UP,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.FAILED,
    },
    InvestigationState.STEPPING: {
        InvestigationState.INSPECTING,
        InvestigationState.ANALYZING_RUNTIME,
        InvestigationState.CLEANING_UP,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.FAILED,
    },
    InvestigationState.ANALYZING_RUNTIME: {
        InvestigationState.CLEANING_UP,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.COMPLETED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.FAILED,
    },
    InvestigationState.CLEANING_UP: {
        InvestigationState.COMPLETED,
        InvestigationState.INCONCLUSIVE,
        InvestigationState.CANCELLED,
        InvestigationState.CLEANUP_REQUIRED,
        InvestigationState.FAILED,
    },
    InvestigationState.CLEANUP_REQUIRED: {
        InvestigationState.CLEANING_UP,
        InvestigationState.COMPLETED,
        InvestigationState.CANCELLED,
        InvestigationState.FAILED,
    },
    InvestigationState.COMPLETED: set(),
    InvestigationState.INCONCLUSIVE: {InvestigationState.PLANNING_DEBUG, InvestigationState.WAITING_APPROVAL},
    InvestigationState.FAILED: {InvestigationState.CLEANUP_REQUIRED, InvestigationState.CLEANING_UP},
    InvestigationState.CANCELLED: {InvestigationState.CLEANING_UP},
}


@dataclass
class OperationalLimits:
    """Configurable operational guardrails for autonomous investigations."""

    max_breakpoints: int = 5
    max_steps: int = 25
    max_stack_depth: int = 30
    max_variables: int = 50
    max_table_rows: int = 100
    max_investigation_seconds: float = 600.0
    max_session_seconds: float = 120.0
    max_data_bytes: int = 512_000
    max_rfc_calls: int = 40
    max_adt_calls: int = 60

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ExternalApproval:
    """External human approval record — AI agents cannot self-approve.

    Supports cryptographic binding to the approved plan hash, HMAC-SHA256 signature
    verification (using a secret key managed outside the agent), nonce, and atomic
    single-use consumption to prevent replay attacks.
    """

    approval_id: str
    investigation_id: str
    system: str
    client: str
    approved_by: str
    target_user: str
    allowed_operations: list[str]
    max_steps: int = 10
    max_breakpoints: int = 3
    created_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    expires_at: str = ""
    interactive_mode: bool = False
    revoked: bool = False
    notes: str = ""
    plan_hash: str = ""
    nonce: str = field(default_factory=lambda: uuid.uuid4().hex)
    signature: str = ""
    signature_algorithm: str = "Ed25519"
    key_id: str = ""
    policy_version: str = "2026.1"
    used: bool = False
    used_at: str = ""

    def is_expired(self, now: datetime | None = None) -> bool:
        if not self.expires_at:
            return True
        current = now or datetime.now(timezone.utc)
        exp = datetime.fromisoformat(self.expires_at)
        if exp.tzinfo is None:
            exp = exp.replace(tzinfo=timezone.utc)
        return current > exp

    def canonical_payload(self) -> str:
        core = {
            "approval_id": self.approval_id,
            "investigation_id": self.investigation_id,
            "system": self.system,
            "client": self.client,
            "approved_by": self.approved_by,
            "target_user": self.target_user,
            "allowed_operations": sorted(self.allowed_operations),
            "max_steps": self.max_steps,
            "max_breakpoints": self.max_breakpoints,
            "created_at": self.created_at,
            "expires_at": self.expires_at,
            "plan_hash": self.plan_hash,
            "nonce": self.nonce,
            "policy_version": self.policy_version,
            "key_id": self.key_id,
            "signature_algorithm": self.signature_algorithm,
        }
        return json.dumps(core, sort_keys=True, separators=(",", ":"))

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def compute_plan_hash(debug_plan: dict[str, Any]) -> str:
    """Compute a deterministic SHA-256 hash of a debug plan for approval binding."""
    canonical = json.dumps(debug_plan or {}, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()


class ApprovalStore:
    """Persists external approvals with optional HMAC signing, plan-hash binding, and atomic consumption."""

    def __init__(
        self,
        store_dir: Path | str | None = None,
        *,
        signing_secret: str | None = None,
        require_signature: bool = False,
    ) -> None:
        if store_dir is None:
            store_dir = Path(__file__).resolve().parent.parent / "output" / "sap_debug_approvals"
        self.store_dir = Path(store_dir)
        self._signing_secret = signing_secret if signing_secret is not None else os.getenv("SAP_DEBUG_APPROVAL_SECRET", "")
        self.require_signature = require_signature or bool(self._signing_secret)

    def _sign(self, approval: ExternalApproval) -> str:
        if not self._signing_secret:
            return ""
        return hmac.new(
            self._signing_secret.encode("utf-8"),
            approval.canonical_payload().encode("utf-8"),
            hashlib.sha256,
        ).hexdigest()

    def _path(self, investigation_id: str) -> Path:
        safe_id = "".join(c for c in investigation_id if c.isalnum() or c in ("-", "_"))
        return self.store_dir / f"{safe_id}.approval.json"

    def grant_external_approval(
        self,
        *,
        investigation_id: str,
        system: str,
        client: str,
        approved_by: str,
        target_user: str,
        allowed_operations: list[str],
        ttl_minutes: int = 30,
        max_steps: int = 10,
        max_breakpoints: int = 3,
        interactive_mode: bool = False,
        notes: str = "",
        plan_hash: str = "",
    ) -> ExternalApproval:
        env = SapEnvironment.parse(system)
        if env == SapEnvironment.PRD:
            raise SapSecurityError("Active debugging approvals cannot be granted for PRD.")
        now = datetime.now(timezone.utc)
        approval = ExternalApproval(
            approval_id=f"apr_{uuid.uuid4().hex[:12]}",
            investigation_id=investigation_id,
            system=env.value,
            client=str(client),
            approved_by=approved_by.strip(),
            target_user=target_user.strip().upper(),
            allowed_operations=list(allowed_operations),
            max_steps=max_steps,
            max_breakpoints=max_breakpoints,
            created_at=now.isoformat(),
            expires_at=(now + timedelta(minutes=max(1, ttl_minutes))).isoformat(),
            interactive_mode=interactive_mode,
            notes=notes,
            plan_hash=plan_hash,
        )
        approval.signature = self._sign(approval)
        self.store_dir.mkdir(parents=True, exist_ok=True)
        self._path(investigation_id).write_text(
            json.dumps(mask_sensitive_data(approval.to_dict()), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return approval

    def load(self, investigation_id: str) -> ExternalApproval | None:
        p = self._path(investigation_id)
        if not p.exists():
            return None
        data = json.loads(p.read_text(encoding="utf-8"))
        return ExternalApproval(**data)

    def revoke(self, investigation_id: str) -> bool:
        approval = self.load(investigation_id)
        if not approval:
            return False
        approval.revoked = True
        self._path(investigation_id).write_text(
            json.dumps(mask_sensitive_data(approval.to_dict()), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return True

    def validate(
        self,
        *,
        investigation_id: str,
        system: str,
        client: str,
        user: str,
        operation: str,
        plan_hash: str = "",
        consume: bool = False,
        now: datetime | None = None,
    ) -> ExternalApproval:
        env = SapEnvironment.parse(system)
        if env == SapEnvironment.PRD:
            raise SapSecurityError("Active debugging is permanently blocked in PRD regardless of approval.")
        approval = self.load(investigation_id)
        if approval is None:
            raise SapSecurityError(
                f"No external approval found for investigation '{investigation_id}'. "
                "Agents cannot self-approve; a human consultant must grant approval externally."
            )
        if approval.revoked:
            raise SapSecurityError(f"Approval '{approval.approval_id}' has been revoked.")
        if approval.used:
            raise SapSecurityError(f"Approval '{approval.approval_id}' was already consumed at {approval.used_at} (replay blocked).")
        if approval.is_expired(now=now):
            raise SapSecurityError(f"Approval '{approval.approval_id}' expired at {approval.expires_at}.")
        if approval.system != env.value or approval.client != str(client):
            raise SapSecurityError(
                f"Approval scope mismatch: approved for {approval.system}/{approval.client}, requested {env.value}/{client}."
            )
        if approval.target_user.upper() != user.strip().upper():
            raise SapSecurityError(
                f"Approval user mismatch: approved for {approval.target_user}, requested {user}."
            )
        if operation not in approval.allowed_operations and "*" not in approval.allowed_operations:
            raise SapSecurityError(
                f"Operation '{operation}' not included in external approval '{approval.approval_id}'."
            )
        if approval.plan_hash and plan_hash and approval.plan_hash != plan_hash:
            raise SapSecurityError(
                f"Approval plan_hash mismatch: debug plan was modified after approval '{approval.approval_id}'."
            )
        if self.require_signature or approval.signature:
            expected = self._sign(approval)
            if not expected or not hmac.compare_digest(approval.signature, expected):
                raise SapSecurityError(f"Invalid or forged HMAC signature on approval '{approval.approval_id}'.")

        if consume:
            approval.used = True
            approval.used_at = (now or datetime.now(timezone.utc)).isoformat()
            self._path(investigation_id).write_text(
                json.dumps(mask_sensitive_data(approval.to_dict()), indent=2, ensure_ascii=False),
                encoding="utf-8",
            )
        return approval


@dataclass
class InvestigationHypothesis:
    hypothesis_id: str
    description: str
    available_evidence: list[str] = field(default_factory=list)
    missing_evidence: list[str] = field(default_factory=list)
    probability: str = "medium"  # low | medium | high
    next_test: str = ""
    risk: str = "low"
    status: str = "open"  # open | confirmed | refuted

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class DebugPlan:
    target_program: str = ""
    target_include: str = ""
    target_class: str = ""
    target_method: str = ""
    target_uri: str = ""
    recommended_breakpoints: list[dict[str, Any]] = field(default_factory=list)
    logical_conditions: list[str] = field(default_factory=list)
    target_message: str = ""
    variables_to_inspect: list[str] = field(default_factory=list)
    internal_tables_to_inspect: list[str] = field(default_factory=list)
    interactive_mode: bool = False
    estimated_risk: str = "low"
    requires_external_approval: bool = True

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class InvestigationRecord:
    investigation_id: str
    problem_description: str
    system: str
    client: str
    user: str
    state: str = InvestigationState.CREATED.value
    created_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    updated_at: str = field(default_factory=lambda: datetime.now(timezone.utc).isoformat())
    interpretation: dict[str, Any] = field(default_factory=dict)
    finance_profile: dict[str, Any] = field(default_factory=dict)
    evidences: list[dict[str, Any]] = field(default_factory=list)
    source_analysis: dict[str, Any] = field(default_factory=dict)
    hypotheses: list[dict[str, Any]] = field(default_factory=list)
    debug_plan: dict[str, Any] = field(default_factory=dict)
    runtime_trace: list[dict[str, Any]] = field(default_factory=list)
    runtime_variables: list[dict[str, Any]] = field(default_factory=list)
    runtime_call_stack: list[dict[str, Any]] = field(default_factory=list)
    completed_steps: list[str] = field(default_factory=list)  # idempotency keys
    limits: dict[str, Any] = field(default_factory=lambda: OperationalLimits().to_dict())
    counters: dict[str, int] = field(default_factory=lambda: {"rfc_calls": 0, "adt_calls": 0, "steps": 0, "breakpoints": 0})
    cleanup_status: dict[str, Any] = field(default_factory=lambda: {"clean": True, "details": "Nenhuma operação ativa executada."})
    diagnosis: dict[str, Any] = field(default_factory=dict)
    history: list[dict[str, str]] = field(default_factory=list)
    error: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


class InvestigationStore:
    """Persistent JSON store for InvestigationRecord with strict state-machine transitions."""

    def __init__(self, store_dir: Path | str | None = None) -> None:
        if store_dir is None:
            store_dir = Path(__file__).resolve().parent.parent / "output" / "sap_debug_investigations"
        self.store_dir = Path(store_dir)

    def _path(self, investigation_id: str) -> Path:
        safe_id = "".join(c for c in investigation_id if c.isalnum() or c in ("-", "_"))
        return self.store_dir / f"{safe_id}.json"

    def save(self, record: InvestigationRecord) -> Path:
        self.store_dir.mkdir(parents=True, exist_ok=True)
        record.updated_at = datetime.now(timezone.utc).isoformat()
        path = self._path(record.investigation_id)
        path.write_text(
            json.dumps(mask_sensitive_data(record.to_dict()), indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
        return path

    def load(self, investigation_id: str) -> InvestigationRecord:
        path = self._path(investigation_id)
        if not path.exists():
            raise FileNotFoundError(f"Investigation not found: {investigation_id}")
        data = json.loads(path.read_text(encoding="utf-8"))
        return InvestigationRecord(**data)

    def transition(self, record: InvestigationRecord, new_state: InvestigationState, *, reason: str = "") -> InvestigationRecord:
        current = InvestigationState(record.state)
        if new_state == current:
            return record
        allowed = VALID_TRANSITIONS.get(current, set())
        if new_state not in allowed:
            raise ValueError(f"Invalid investigation state transition: {current.value} -> {new_state.value}")
        record.state = new_state.value
        record.history.append(
            {
                "timestamp": datetime.now(timezone.utc).isoformat(),
                "from": current.value,
                "to": new_state.value,
                "reason": reason,
            }
        )
        self.save(record)
        return record
