class EnvironmentCheckError(Exception):
    """El entorno local no permite ejecutar el proceso."""

class NoValidHeaderError(Exception):
    """"This workbook doesn't contanin any valid Header row"""