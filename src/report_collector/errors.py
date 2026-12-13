class EnvironmentCheckError(Exception):
    """El entorno local no permite ejecutar el proceso."""


class NoValidHeaderError(Exception):
    """El workbook no tiene ninguna fila de encabezado válida."""
