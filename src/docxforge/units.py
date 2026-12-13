"""Unidades de medida.

Internamente o Word usa *twips* (1/20 de ponto) para página, recuos e espaçamentos,
meios-pontos para tamanho de fonte e EMU (English Metric Units) para imagens.
As funções abaixo devolvem sempre twips; ``to_emu`` converte twips em EMU.
"""

from __future__ import annotations

from dataclasses import dataclass

TWIPS_PER_INCH = 1440
EMU_PER_TWIP = 635


def pt(value: float) -> int:
    return round(value * 20)


def inch(value: float) -> int:
    return round(value * TWIPS_PER_INCH)


def cm(value: float) -> int:
    return round(value * TWIPS_PER_INCH / 2.54)


def mm(value: float) -> int:
    return cm(value / 10)


def to_emu(twips: int) -> int:
    return int(twips * EMU_PER_TWIP)


@dataclass(frozen=True)
class PageSize:
    width: int
    height: int

    def landscape(self) -> "PageSize":
        return PageSize(self.height, self.width)


A4 = PageSize(cm(21), cm(29.7))
LETTER = PageSize(inch(8.5), inch(11))
OFICIO = PageSize(cm(21.6), cm(33))


@dataclass(frozen=True)
class Margins:
    """Margens em twips. O padrão segue a ABNT NBR 14724 (3/3/2/2 cm)."""

    top: int = cm(3)
    bottom: int = cm(2)
    left: int = cm(3)
    right: int = cm(2)
    header: int = cm(1.25)
    footer: int = cm(1.25)
