from __future__ import annotations

__all__ = [
    'AttachmentABC',
]

import abc
import weakref

from functools import cached_property
from typing import Optional, Tuple, Type

from .. import constants
from ..enums import AttachmentType


class AttachmentABC(abc.ABC):
    @abc.abstractmethod
    def getMimetype(self) -> Optional[str]:
        ...

    # Defined for safety in one method.
    def isAttachmentContactPhoto(self) -> bool:
        return False

    @abc.abstractmethod
    def save(self, **kwargs) -> constants.SAVE_TYPE:
        ...

    @property
    @abc.abstractmethod
    def cid(self) -> Optional[str]:
        """
        The content ID for the attachment.
        """
        ...

    @property
    def contentId(self) -> Optional[str]:
        """
        Alias of :attr:`cid`.
        """
        return self.cid

    @property
    @abc.abstractmethod
    def data(self) -> Optional[object]:
        """
        The data for this attachment.
        """

    @cached_property
    def dataType(self) -> Optional[Type[object]]:
        """
        The class that the data type will use, if it can be retrieved.

        This is a safe way to do type checking on data before knowing if it will
        raise an exception. Returns ``None`` if no data will be returned or if
        an exception will be raised.
        """
        try:
            return None if self.data is None else self.data.__class__
        except Exception:
            # All exceptions that accessing data would cause should be silenced.
            return None

    @property
    def hidden(self) -> bool:
        return False

    @cached_property
    def mimetype(self) -> Optional[str]:
        """
        The reported mimetype of the attachment.
        """
        return self.getMimetype()

    @property
    @abc.abstractmethod
    def name(self) -> Optional[str]:
        """
        The reported name of this attachment.
        """

    @property
    @abc.abstractmethod
    def treePath(self) -> Tuple[weakref.ReferenceType, ...]:
        """
        A path, as a tuple of instances, needed to get to this instance through
        the MSGFile-Attachment tree.
        """

    @property
    @abc.abstractmethod
    def type(self) -> AttachmentType:
        """
        An enum value that identifies the type of attachment.
        """