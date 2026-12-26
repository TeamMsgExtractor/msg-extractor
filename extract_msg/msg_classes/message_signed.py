__all__ = [
    'MessageSigned',
]


from typing import TypeVar

from .message_signed_base import MessageSignedBase
from ..attachments import AttachmentABC


_T = TypeVar('_T', bound = AttachmentABC)


class MessageSigned(MessageSignedBase[_T]):
    """
    Parser for Signed Microsoft Outlook message files.
    """
