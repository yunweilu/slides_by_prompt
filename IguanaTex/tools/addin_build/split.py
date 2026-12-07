def split_source(text):
    """Split VBA module text into (attribute header lines, body) - drops VERSION/BEGIN..END file header."""
    lines = text.replace('\r\n', '\n').split('\n')
    i = 0
    if lines and lines[0].startswith('VERSION'):
        i = 1
        if lines[i].strip().upper().startswith('BEGIN'):
            depth = 0
            while True:
                s = lines[i].strip().upper()
                if s.startswith('BEGIN'): depth += 1
                elif s == 'END': depth -= 1
                i += 1
                if depth == 0: break
    hdr = []
    while i < len(lines) and lines[i].startswith('Attribute '):
        hdr.append(lines[i]); i += 1
    return hdr, '\n'.join(lines[i:])
