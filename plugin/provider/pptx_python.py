from typing import Any

from dify_plugin import ToolProvider


class PptxPythonProvider(ToolProvider):
    def _validate_credentials(self, credentials: dict[str, Any]) -> None:
        """
        This tool requires no credentials.
        """
        return
