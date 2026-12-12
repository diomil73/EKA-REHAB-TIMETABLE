"""Narrow VBA readback equivalence: only identifier/comment letter case may vary.

Excel's VBA editor can recase identifiers on AddFromString/readback.  Changes
inside quoted strings remain significant and must never be overlooked.  Exact
whitespace, punctuation, noncase characters and line structure are required.
"""


def _segments(line: str) -> tuple[tuple[str, str], ...]:
    """Lex one VBA line with doubled quote escapes and apostrophe comments."""
    output: list[tuple[str, str]] = []
    pos = 0
    start = 0
    while pos < len(line):
        char = line[pos]
        if char == "'":
            if start < pos:
                output.append(("code", line[start:pos]))
            output.append(("comment", line[pos:]))
            return tuple(output)
        if char != '"':
            pos += 1
            continue
        if start < pos:
            output.append(("code", line[start:pos]))
        begin = pos
        pos += 1
        terminated = False
        while pos < len(line):
            if line[pos] == '"':
                if pos + 1 < len(line) and line[pos + 1] == '"':
                    pos += 2
                    continue
                pos += 1
                terminated = True
                break
            pos += 1
        if not terminated:
            # Malformed string is never accepted as an equivalent readback.
            return (("invalid", line),)
        output.append(("literal", line[begin:pos]))
        start = pos
    if start < len(line):
        output.append(("code", line[start:]))
    return tuple(output)


def equivalent_vba_readback(expected: str, actual: str) -> bool:
    """Accept ONLY case changes outside quoted literals, not blanket casefold.

    Assumes COM VBA source and Python source represent the same original module.
    Every quoted literal is compared byte-for-character, including escaped quotes.
    """
    left = expected.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    right = actual.replace("\r\n", "\n").replace("\r", "\n").rstrip("\n")
    if left == right:
        return True
    if left.count("\n") != right.count("\n"):
        return False
    for old_line, new_line in zip(left.split("\n"), right.split("\n")):
        old_parts = _segments(old_line)
        new_parts = _segments(new_line)
        if len(old_parts) != len(new_parts):
            return False
        for (old_kind, old), (new_kind, new) in zip(old_parts, new_parts):
            if old_kind != new_kind or old_kind == "invalid":
                return False
            if old_kind == "literal":
                if old != new:
                    return False
            elif old.casefold() != new.casefold():
                return False
    return True
