class RecoveryError(Exception):
    """Error base del toolkit."""


class InvalidFileError(RecoveryError):
    """El archivo no es un Excel válido (no es ZIP o está dañado)."""


class BackupError(RecoveryError):
    """No se pudo crear el archivo de respaldo."""


class AnalysisError(RecoveryError):
    """Error durante el análisis del archivo."""
