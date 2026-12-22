from __future__ import annotations

__all__ = [
    'MSGPath',
]

import copy

from typing import Tuple


class MSGPath:
    def __init__(self, *items):
        self.__lowerCompare = ''
        # If we get an MSGPath as our only item, then we need to copy it and we
        # are done!
        if len(items) == 1 and isinstance(items[0], MSGPath):
            self.__parts = copy.copy(items[0].__parts)
            self.__lowerCompare = items[0].__lowerCompare
            self.__str = items[0].__str
            return

        # Now, we figure out what types of things we have been given.
        self.__parts = []
        self._combineWith(*items)

    def __bool__(self) -> bool:
        return bool(self.__parts)

    def __truediv__(self, other) -> MSGPath:
        # Merge the two paths into a new object.
        return self.__class__(self, other)

    def __eq__(self, other) -> bool:
        if not isinstance(other, MSGPath):
            other = MSGPath(other)
        return self.__lowerCompare == other.__lowerCompare

    def __getitem__(self, index: int) -> str:
            return self.__parts[index]

    def __len__(self) -> int:
        return len(self.__parts)

    def __lt__(self, other) -> bool:
        if not isinstance(other, MSGPath):
            other = MSGPath(other)
        return self.__lowerCompare < other.__lowerCompare

    def __repr__(self) -> str:
        return f'{self.__class__.__name__}(\'{self}\')'

    def __str__(self) -> str:
        return self.__str

    def _combineWith(self, *others, gen = True) -> None:
        """
        Internal function used for combining path-like items.

        :param gen: Controls whether properties based on the parts list are
                    generated at the end of the call.
        """
        for item in others:
            if isinstance(item, MSGPath):
                self.__parts += item.__parts
            elif len(item) > 0:
                if isinstance(item, str):
                    externalParts = item.replace('\\', '/').split('/')
                    if len(externalParts) > 1:
                        self._combineWith(*externalParts, gen = False)
                    else:
                        # We need to validate the characters in the string.
                        if len(item) > 31:
                            raise ValueError(f'MSG path components cannot excede 31 characters in lengths (got {len(item)}).')
                        if '!' in item or ':' in item:
                            raise ValueError('Illegal character ("!" or ":") found in MSG path.')
                        self.__parts.append(item)
                elif isinstance(item, (tuple, list)):
                    self._combineWith(*item, gen = False)

        if gen:
            self.__str = '/'.join(self.__parts)
            self.__lowerCompare = self.__str.lower()


    # I would have used __add__ for this but that might obfuscate wrong usage.
    def add(self, tail: str) -> MSGPath:
        """
        Adds the tail to the last item in the path, without a separator.
        """
        return self.__class__(str(self) + tail)

    def isRelativeTo(self, *other) -> bool:
        return self.lowerCompare.startswith(MSGPath(*other).lowerCompare + '/')

    def relativeTo(self, *other) -> MSGPath:
        otherPath = MSGPath(*other)

        # First check that we are going relative to anything. If it's blank, we
        # just leave the path alone entirely.
        if not otherPath:
            return self

        if not self.isRelativeTo(otherPath):
            raise ValueError(f'{self!r} is not relative to {otherPath!r}.')
        return MSGPath(self.parts[len(otherPath.parts):])

    @property
    def lowerCompare(self) -> str:
        return self.__lowerCompare

    @property
    def parts(self) -> Tuple[str, ...]:
        return tuple(self.__parts)