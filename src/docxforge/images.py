"""Leitura das dimensões de PNG, JPEG e GIF sem dependências externas."""

from __future__ import annotations

import struct


def image_info(data: bytes) -> tuple[str, int, int, float]:
    """Retorna (extensão, largura_px, altura_px, dpi)."""
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        width, height = struct.unpack(">II", data[16:24])
        dpi = 96.0
        pos = 8
        while pos + 8 <= len(data):
            length, chunk = struct.unpack(">I4s", data[pos:pos + 8])
            if chunk == b"pHYs" and length == 9:
                ppu_x, _, unit = struct.unpack(">IIB", data[pos + 8:pos + 17])
                if unit == 1 and ppu_x:
                    dpi = ppu_x * 0.0254
                break
            if chunk == b"IDAT":
                break
            pos += 12 + length
        return "png", width, height, dpi
    if data[:2] == b"\xff\xd8":
        dpi = 96.0
        pos = 2
        while pos < len(data):
            if data[pos] != 0xFF:
                pos += 1
                continue
            marker = data[pos + 1]
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                pos += 2
                continue
            length = struct.unpack(">H", data[pos + 2:pos + 4])[0]
            if marker == 0xE0 and data[pos + 4:pos + 9] == b"JFIF\x00":
                units, xd = data[pos + 11], struct.unpack(">H", data[pos + 12:pos + 14])[0]
                if units == 1 and xd:
                    dpi = float(xd)
                elif units == 2 and xd:
                    dpi = xd * 2.54
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                height, width = struct.unpack(">HH", data[pos + 5:pos + 9])
                return "jpeg", width, height, dpi
            pos += 2 + length
        raise ValueError("JPEG sem marcador SOF: arquivo corrompido?")
    if data[:6] in (b"GIF87a", b"GIF89a"):
        width, height = struct.unpack("<HH", data[6:10])
        return "gif", width, height, 96.0
    raise ValueError("Formato de imagem não suportado (use PNG, JPEG ou GIF).")
