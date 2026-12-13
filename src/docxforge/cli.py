"""Linha de comando: ``docxforge render | fill | placeholders | lang``."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .spec import render
from .template import MissingKeysError, fill_template, find_placeholders, set_language


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="docxforge", description="Gera e preenche DOCX via XML.")
    sub = parser.add_subparsers(dest="command", required=True)

    p_render = sub.add_parser("render", help="Gera DOCX a partir de uma especificação JSON.")
    p_render.add_argument("spec", type=Path)
    p_render.add_argument("output", type=Path)

    p_fill = sub.add_parser("fill", help="Preenche marcadores {{chave}} de um modelo DOCX.")
    p_fill.add_argument("template", type=Path)
    p_fill.add_argument("data", type=Path, help="Arquivo JSON com os valores.")
    p_fill.add_argument("output", type=Path)
    p_fill.add_argument("--strict", action="store_true", help="Falha se faltar algum valor.")

    p_ph = sub.add_parser("placeholders", help="Lista os marcadores de um modelo DOCX.")
    p_ph.add_argument("template", type=Path)

    p_lang = sub.add_parser("lang", help="Define o idioma de revisão de um DOCX.")
    p_lang.add_argument("input", type=Path)
    p_lang.add_argument("output", type=Path)
    p_lang.add_argument("--lang", default="pt-BR")

    args = parser.parse_args(argv)
    if args.command == "render":
        render(args.spec, args.output)
        print(f"Gerado: {args.output}")
    elif args.command == "fill":
        data = json.loads(args.data.read_text(encoding="utf-8"))
        try:
            result = fill_template(args.template, args.output, data, strict=args.strict)
        except MissingKeysError as exc:
            print(f"Marcadores sem valor: {', '.join(exc.args[0])}", file=sys.stderr)
            return 2
        print(f"{result['replaced']} marcador(es) substituído(s).")
        if result["missing"]:
            print(f"Sem valor: {', '.join(result['missing'])}", file=sys.stderr)
    elif args.command == "placeholders":
        for name in find_placeholders(args.template):
            print(name)
    elif args.command == "lang":
        set_language(args.input, args.output, args.lang)
        print(f"Idioma {args.lang} aplicado em {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
