"""Errors and warnings exposed by the Residential reader."""

class CloudDataError(RuntimeError):
    """The published dataset could not be retrieved or its schema is unsupported."""


class SourceDataWarning(UserWarning):
    """The published snapshot contains unresolved official-source refresh errors."""
