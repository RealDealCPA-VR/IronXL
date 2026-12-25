"""IronXL — Semantic Workbook Compiler.

Learn once. Recreate repeatedly. Verify every result.
"""
from .errors import (IronXLError, InvalidInputError, PreconditionError, UnsafeInputError, UnsupportedFormatError,
                     UnsupportedOperationError, VerificationError)
from .runtime.api import (amend, diff, explain_cell, inspect, learn, load_plan, plan, recreate, reference_data,
                          rollback, verify)
from .version import __version__

__all__ = ["learn", "inspect", "explain_cell", "plan", "load_plan", "recreate", "verify", "diff", "amend",
           "rollback", "reference_data", "IronXLError", "InvalidInputError", "UnsafeInputError",
           "UnsupportedFormatError", "UnsupportedOperationError", "PreconditionError", "VerificationError",
           "__version__"]
