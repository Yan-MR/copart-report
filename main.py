from __future__ import annotations

import argparse
from pathlib import Path

from copart_report.gui import CopartApp, run_generation


def main() -> None:
    parser = argparse.ArgumentParser(description="Gerador de relatorio de coparticipacao.")
    parser.add_argument("--base-9507", dest="base_9507", help="Caminho da planilha 9507.")
    parser.add_argument("--copart", help="Caminho da planilha copart.")
    parser.add_argument("--afastamento", help="Caminho da planilha de afastamentos.")
    parser.add_argument("--reembolsados", help="Caminho da planilha de reembolsados.")
    parser.add_argument("--ativos", help="Caminho da base de colaboradores ativos.")
    parser.add_argument("--desligados", help="Caminho da base de colaboradores desligados.")
    parser.add_argument("--saida", default="outputs", help="Pasta de saida do relatorio.")
    parser.add_argument("--inicio", default="01/2021", help="Mes inicial. Exemplo: 01/2021.")
    parser.add_argument("--fim", help="Mes final. Exemplo: 05/2026. Se omitido, usa a competencia mais atual das bases.")
    parser.add_argument("--no-gui", action="store_true", help="Executa pelo terminal sem abrir a interface.")
    args = parser.parse_args()

    if args.no_gui or args.base_9507 or args.copart:
        if not args.base_9507 or not args.copart:
            parser.error("Para usar --no-gui informe --base-9507 e --copart.")
        output_path = run_generation(
            path_9507=Path(args.base_9507),
            path_copart=Path(args.copart),
            path_afastamento=Path(args.afastamento) if args.afastamento else None,
            path_reembolsado=Path(args.reembolsados) if args.reembolsados else None,
            path_ativos=Path(args.ativos) if args.ativos else None,
            path_desligados=Path(args.desligados) if args.desligados else None,
            output_dir=Path(args.saida),
            start_month_text=args.inicio,
            end_month_text=args.fim or "",
        )
        print(f"Relatorio gerado: {output_path}")
        return

    try:
        app = CopartApp()
    except RuntimeError as exc:
        parser.exit(1, f"{exc}\n")
    app.mainloop()


if __name__ == "__main__":
    main()
