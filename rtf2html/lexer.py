"""Low level RTF tokenizer and group tree builder."""
from __future__ import annotations

from dataclasses import dataclass, field


@dataclass
class Control:
    name: str
    param: int | None = None
    has_param: bool = False
    ignorable: bool = False


@dataclass
class Symbol:
    char: str


@dataclass
class Text:
    data: bytes


@dataclass
class HexByte:
    value: int


@dataclass
class BinData:
    data: bytes


@dataclass
class Group:
    children: list = field(default_factory=list)

    # filled by the parser
    dest: str | None = None
    ignorable: bool = False


Node = Control | Symbol | Text | HexByte | BinData | Group


class Lexer:
    def __init__(self, data: bytes):
        self.data = data
        self.n = len(data)
        self.i = 0

    def tokens(self):
        data, n = self.data, self.n
        i = 0
        while i < n:
            b = data[i]
            if b == 0x7B:  # {
                yield GroupOpen
                i += 1
            elif b == 0x7D:  # }
                yield GroupClose
                i += 1
            elif b == 0x5C:  # backslash
                if i + 1 >= n:
                    i += 1
                    continue
                c = data[i + 1]
                if c in (0x0A, 0x0D):
                    # A backslash before a newline is a paragraph break.
                    yield Control("par", None, False)
                    i += 2
                    if c == 0x0D and i < n and data[i] == 0x0A:
                        i += 1
                elif c == 0x27:  # hex escape
                    if i + 3 < n:
                        try:
                            val = int(data[i + 2:i + 4], 16)
                        except ValueError:
                            val = None
                        if val is not None:
                            yield HexByte(val)
                            i += 4
                            continue
                    i += 2
                elif (0x41 <= c <= 0x5A) or (0x61 <= c <= 0x7A):  # letter
                    j = i + 1
                    while j < n and ((0x41 <= data[j] <= 0x5A) or (0x61 <= data[j] <= 0x7A)):
                        j += 1
                    name = data[i + 1:j].decode("latin-1")
                    has_param = False
                    param = None
                    k = j
                    if k < n and (data[k] == 0x2D or 0x30 <= data[k] <= 0x39):
                        m = k + 1
                        while m < n and 0x30 <= data[m] <= 0x39:
                            m += 1
                        try:
                            param = int(data[k:m])
                            has_param = True
                        except ValueError:
                            param = None
                        k = m
                    # a single space terminates a control word
                    if k < n and data[k] == 0x20:
                        k += 1
                    if name == "bin" and has_param and param is not None and param >= 0:
                        end = k + param
                        yield BinData(data[k:min(end, n)])
                        i = min(end, n)
                    else:
                        yield Control(name, param, has_param)
                        i = k
                elif c == 0x2A:  # \*
                    yield Symbol("*")
                    i += 2
                elif c in (0x5C, 0x7B, 0x7D):
                    yield Symbol(chr(c))
                    i += 2
                else:
                    yield Symbol(chr(c))
                    i += 2
            elif b in (0x0A, 0x0D):
                i += 1
            else:
                j = i
                out = bytearray()
                while j < n and data[j] not in (0x7B, 0x7D, 0x5C, 0x0A, 0x0D):
                    out.append(data[j])
                    j += 1
                if out:
                    yield Text(bytes(out))
                i = j


# Sentinels (immutable singletons)
class _GroupOpen:
    pass


class _GroupClose:
    pass


GroupOpen = _GroupOpen()
GroupClose = _GroupClose()


def parse_groups(data: bytes) -> Group:
    """Tokenize and build a tree.  The returned Group is the document root."""
    root = Group()
    stack = [root]
    for tok in Lexer(data).tokens():
        if tok is GroupOpen:
            g = Group()
            stack[-1].children.append(g)
            stack.append(g)
        elif tok is GroupClose:
            if len(stack) > 1:
                stack.pop()
        else:
            stack[-1].children.append(tok)
    return root
