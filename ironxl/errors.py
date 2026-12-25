"""Typed errors. Every error carries the CLI exit code it maps to.

Exit codes (PRD section 3.2):
    0 verified success
    2 unresolved review
    3 unsupported / unsafe operation
    4 verification failure
    5 I/O or invalid input
"""
from __future__ import annotations

EXIT_VERIFIED = 0
EXIT_REVIEW = 2
EXIT_UNSAFE = 3
EXIT_VERIFY_FAILED = 4
EXIT_INVALID = 5


class IronXLError(Exception):
    exit_code = EXIT_INVALID
    code = "ironxl_error"

    def __init__(self, message: str, *, details: dict | None = None):
        super().__init__(message)
        self.message = message
        self.details = details or {}

    def to_dict(self) -> dict:
        return {"error": self.code, "message": self.message, "details": self.details,
                "exit_code": self.exit_code}


class InvalidInputError(IronXLError):
    code = "invalid_input"
    exit_code = EXIT_INVALID


class UnsafeInputError(IronXLError):
    """Malformed or adversarial input (zip bomb, traversal, XML entities...)."""
    code = "unsafe_input"
    exit_code = EXIT_INVALID


class UnsupportedFormatError(IronXLError):
    code = "unsupported_format"
    exit_code = EXIT_UNSAFE


class UnsupportedOperationError(IronXLError):
    """An edit would touch a feature without certified remapping: fail closed."""
    code = "unsupported_operation"
    exit_code = EXIT_UNSAFE


class PreconditionError(IronXLError):
    """Hashes or plan prerequisites no longer hold."""
    code = "precondition_failed"
    exit_code = EXIT_UNSAFE


class VerificationError(IronXLError):
    code = "verification_failed"
    exit_code = EXIT_VERIFY_FAILED


class OutputExistsError(IronXLError):
    code = "output_exists"
    exit_code = EXIT_INVALID


class CancelledError(IronXLError):
    code = "cancelled"
    exit_code = EXIT_INVALID
