class OncoError(Exception):
    """Base application exception."""


class ValidationError(OncoError):
    """Raised when scientific or user input is invalid."""


class ConfigurationError(OncoError):
    """Raised for invalid environment/configuration values."""


class DatabaseError(OncoError):
    """Raised when database operations fail."""