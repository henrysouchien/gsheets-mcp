"""Google Sheets MCP package."""

__version__ = "1.1.0"
# Broker mode still speaks wire contract 1.0, unchanged. Local mode speaks 1.1,
# which adds the optional `account` input and the `account` result field.
CONTRACT_VERSIONS = {"broker": "1.0", "local": "1.1"}

__all__ = ["CONTRACT_VERSIONS", "__version__"]
