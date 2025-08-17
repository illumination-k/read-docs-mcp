import abc

from pathlib import Path


class IReader(abc.ABC):
    """
    Abstract base class for document readers.
    """

    def read(self, path: str | Path) -> str:
        """
        Read the content of a document from the given path.

        :param path: The path to the document.
        :return: The content of the document as a string.
        """

        return self._read(Path(path) if isinstance(path, str) else path)

    @abc.abstractmethod
    def _read(self, path: Path) -> str:
        """
        Read the content of a document from the given path.

        :param path: The path to the document.
        :return: The content of the document as a string.
        """
        pass
