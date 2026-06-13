from __future__ import annotations


def unlock_vba_project(data: bytes) -> tuple[bytes, bool]:
    """
    Invalida las claves CMG / DPB / GC en el PROJECT stream del vbaProject.bin
    cambiando su primera letra a 'X'.

    Esto hace que Excel no reconozca las claves de protección y abra el proyecto
    sin pedir contraseña. El número de bytes permanece idéntico, por lo que la
    estructura OLE Compound File queda intacta.
    """
    buf = bytearray(data)
    changed = False

    pos = buf.find(b'CMG="')
    if pos != -1:
        buf[pos] = ord("X")   # CMG → XMG
        changed = True

    pos = buf.find(b'DPB="')
    if pos != -1:
        buf[pos] = ord("X")   # DPB → XPB
        changed = True

    # GC= aparece al inicio de línea; buscar \nGC=" o \r\nGC="
    for pattern in (b'\nGC="', b'\r\nGC="'):
        pos = buf.find(pattern)
        if pos != -1:
            gc_pos = pos + len(pattern) - 3   # posición de 'G' en GC="
            buf[gc_pos] = ord("X")            # GC → XC
            changed = True
            break

    return bytes(buf), changed
