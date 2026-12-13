class EnvironmentCheckError(Exception):
    """The local environment does not allow the process to run."""


class NoValidHeaderError(Exception):
    """The workbook has no valid header row."""
