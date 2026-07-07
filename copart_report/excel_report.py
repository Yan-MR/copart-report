from __future__ import annotations

from decimal import Decimal
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .models import AnalysisResult, PersonResult
from .utils import label_month

CURRENCY_FORMAT = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
DATE_FORMAT = "dd/mm/yyyy"
VISUAL_ROW_LIMIT = 1_000_000

FILL_DARK = PatternFill("solid", fgColor="1F2937")
FILL_BLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_LIGHT_BLUE = PatternFill("solid", fgColor="DDEBF7")
FILL_GREEN = PatternFill("solid", fgColor="E2F0D9")
FILL_YELLOW = PatternFill("solid", fgColor="FFF2CC")
FILL_ORANGE = PatternFill("solid", fgColor="FCE4D6")
FILL_RED = PatternFill("solid", fgColor="F4CCCC")

FONT_WHITE_BOLD = Font(color="FFFFFF", bold=True)
FONT_BOLD = Font(bold=True)
FONT_RED = Font(color="C00000")
FONT_GREEN = Font(color="375623")

CENTER = Alignment(horizontal="center", vertical="center")
LEFT_WRAP = Alignment(horizontal="left", vertical="top", wrap_text=True)
LEFT_ALIGN = Alignment(horizontal="left", vertical="center")

SUMMARY_HEADERS = [
    "Matricula",
    "Nome",
    "Status cadastral",
    "Total copart enviada",
    "Total desconto",
    "Total boleto pago",
    "Saldo final",
    "Valor a reembolsar",
    "Valor reembolsado",
    "Resultado final",
    "Primeiro mes problema",
    "Observacao",
    "Qtd. meses analisados",
]

DESLIGADOS_HEADERS = [
    "Matricula",
    "Nome",
    "Data desligamento",
]


def save_excel_report(result: AnalysisResult, output_path: Path) -> Path:
    """Save a practical workbook quickly, even with tens of thousands of people."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook(write_only=True)
    _write_summary(wb, result)
    _write_desligados(wb, result)
    _write_visual_report(wb, result)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    wb.save(output_path)
    return output_path


def _write_summary(wb: Workbook, result: AnalysisResult) -> None:
    ws = wb.create_sheet("Resumo")
    _set_widths(ws, [14, 36, 18, 18, 16, 18, 14, 18, 18, 28, 18, 58, 20])
    ws.freeze_panes = "A2"
    people = [person for person in result.people if person.situacao_cadastral != "Desligado"]
    ws.auto_filter.ref = f"A1:M{len(people) + 1}"
    ws.append(_header_cells(ws, SUMMARY_HEADERS))

    people = sorted(result.people, key=lambda person: (_status_order(person.resultado_final), person.matricula))
    for person in people:
        if person.situacao_cadastral == "Desligado":
            continue
        row = [
            person.matricula,
            person.nome,
            person.situacao_cadastral,
            _as_float(person.total_copart_enviada),
            _as_float(person.total_desconto),
            _as_float(person.total_boleto_pago),
            _as_float(person.saldo_final),
            _as_float(person.valor_reembolso),
            _as_float(person.valor_reembolsado),
            person.resultado_final,
            label_month(person.primeiro_mes_problema) if person.primeiro_mes_problema else "",
            person.observacao,
            len(result.months),
        ]
        ws.append(_summary_cells(ws, row, person.resultado_final))


def _write_desligados(wb: Workbook, result: AnalysisResult) -> None:
    people = sorted(
        (person for person in result.people if person.situacao_cadastral == "Desligado"),
        key=lambda person: (person.data_desligamento is None, person.data_desligamento, person.matricula),
    )
    ws = wb.create_sheet("Desligados")
    _set_widths(ws, [14, 42, 18])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:C{len(people) + 1}"
    ws.append(_header_cells(ws, DESLIGADOS_HEADERS))

    for person in people:
        ws.append(
            _plain_cells(
                ws,
                [person.matricula, person.nome, person.data_desligamento or ""],
                wrap_cols={2},
                date_cols={3},
            )
        )


def _write_visual_report(wb: Workbook, result: AnalysisResult) -> None:
    people = sorted(
        (person for person in result.people if person.situacao_cadastral != "Desligado" and person.records),
        key=lambda item: (_status_order(item.resultado_final), item.matricula),
    )
    chunks = _visual_chunks(people)

    for index, chunk in enumerate(chunks, start=1):
        sheet_name = "Relatorio visual" if index == 1 else f"Relatorio visual {index}"
        _write_visual_sheet(wb, sheet_name, chunk)


def _write_visual_sheet(wb: Workbook, sheet_name: str, people: list[PersonResult]) -> None:
    max_search_row = max(3, 2 + sum(_visual_block_size(person) for person in people))
    ws = wb.create_sheet(sheet_name)
    _set_widths(ws, [12, 28, 18, 16, 18, 24, 52, 24, 18, 18, 54, 3, 24, 32, 28])
    ws.freeze_panes = "A3"

    ws.append(
        _visual_global_header(
            ws,
            [
                "Matricula / Mes",
                "Nome / Copart enviada",
                "Status / Acumulo anterior",
                "Indicador / Desconto",
                "Valor / Acumulo seguinte",
                "Sistema / Acumulo seguinte sistema",
                "Rubricas desconto",
                "Resultado final",
                "Valor a reembolsar",
                "Valor reembolsado",
                "Situacao / Observacao",
                "",
                "Pesquisar",
                "Digite nome ou matricula",
                "Atalho",
            ],
        )
    )
    ws.append(
        _search_row(
            ws,
            [
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "",
                "Busca",
                "",
                f'=IF(N2="","",IFERROR(HYPERLINK("#\'{sheet_name}\'!A"&MATCH("*"&N2&"*",$A$3:$A${max_search_row},0)+2,"Ir para matricula"),IFERROR(HYPERLINK("#\'{sheet_name}\'!A"&MATCH("*"&N2&"*",$B$3:$B${max_search_row},0)+2,"Ir para nome"),"Nao encontrado")))',
            ],
        )
    )

    for person in people:
        title = [
            person.matricula,
            person.nome or "Nome nao encontrado",
            person.situacao_cadastral,
            "Saldo final",
            _as_float(person.saldo_final),
            "Reembolso",
            _as_float(person.valor_reembolso),
            "Reembolsado",
            _as_float(person.valor_reembolsado),
            person.resultado_final,
            person.observacao,
        ]
        ws.append(_visual_title_cells(ws, title, person.resultado_final))
        ws.append(_header_cells(ws, ["Mes", "Copart enviada", "Acumulo mes anterior", "Desconto", "Acumulo mes seguinte", "Acumulo mes Seguinte Sistema", "Rubricas desconto / acumulado", "Resultado final", "Valor a reembolsar", "Valor reembolsado", "Situacao do mes"]))

        for record in person.records:
            issue_line = _is_issue_line(person, record)
            acumulo_mismatch = _has_acumulo_sistema_mismatch(record)
            values = [
                label_month(record.month),
                _as_float(record.copart_enviada),
                _as_float(record.acumulo_anterior),
                _as_float(record.desconto),
                _as_float(record.acumulo_seguinte),
                _as_float(record.acumulo_seguinte_sistema),
                _rubricas_detail(record),
                person.resultado_final if issue_line else "",
                _as_float(person.valor_reembolso) if issue_line and person.valor_reembolso > 0 else "",
                _as_float(person.valor_reembolsado) if issue_line and person.valor_reembolsado > 0 else "",
                _display_situation(record, acumulo_mismatch),
            ]
            ws.append(_visual_month_cells(ws, values, record.situacao_mes, person.resultado_final if issue_line else "", acumulo_mismatch))

        ws.append([])

    if not people:
        ws.append(_header_cells(ws, ["Resultado"]))
        ws.append(["Nenhum problema encontrado."])


def _visual_chunks(people: list[PersonResult]) -> list[list[PersonResult]]:
    if not people:
        return [[]]

    chunks: list[list[PersonResult]] = []
    current: list[PersonResult] = []
    current_rows = 2
    for person in people:
        block_size = _visual_block_size(person)
        if current and current_rows + block_size > VISUAL_ROW_LIMIT:
            chunks.append(current)
            current = []
            current_rows = 2
        current.append(person)
        current_rows += block_size

    if current:
        chunks.append(current)
    return chunks


def _visual_block_size(person: PersonResult) -> int:
    return 3 + len(person.records)


def _header_cells(ws, values: Iterable[object]) -> list[WriteOnlyCell]:
    cells: list[WriteOnlyCell] = []
    for value in values:
        cell = WriteOnlyCell(ws, value=value)
        cell.fill = FILL_BLUE
        cell.font = FONT_BOLD
        cell.alignment = CENTER
        cells.append(cell)
    return cells


def _visual_global_header(ws, values: Iterable[object]) -> list[WriteOnlyCell]:
    cells: list[WriteOnlyCell] = []
    for value in values:
        cell = WriteOnlyCell(ws, value=value)
        cell.fill = FILL_DARK
        cell.font = FONT_WHITE_BOLD
        cell.alignment = CENTER
        cells.append(cell)
    return cells


def _search_row(ws, values: Iterable[object]) -> list[WriteOnlyCell]:
    cells = _plain_cells(ws, values, wrap_cols={15})
    for index, cell in enumerate(cells, start=1):
        if index in {13, 14, 15}:
            cell.fill = FILL_LIGHT_BLUE if index != 14 else FILL_YELLOW
            cell.font = FONT_BOLD
            cell.alignment = CENTER if index != 15 else LEFT_WRAP
    return cells


def _summary_cells(ws, values: list[object], status: str) -> list[WriteOnlyCell]:
    cells = _plain_cells(ws, values, money_cols={4, 5, 6, 7, 8, 9}, wrap_cols={2, 12})
    status_cell = cells[9]
    status_cell.fill = _status_fill(status)
    status_cell.font = FONT_RED if status in {"Reembolsar", "Parcialmente reembolsado", "Saldo pendente"} else FONT_GREEN
    status_cell.alignment = CENTER
    if status in {"Reembolsar", "Parcialmente reembolsado"}:
        cells[7].font = FONT_RED
    if status == "Saldo pendente":
        cells[6].font = FONT_RED
    if (cells[8].value or 0) > 0:
        cells[8].font = FONT_GREEN
    return cells


def _visual_title_cells(ws, values: list[object], status: str) -> list[WriteOnlyCell]:
    cells = _plain_cells(ws, values, money_cols={5, 7, 9}, wrap_cols={2, 11})
    for index, cell in enumerate(cells, start=1):
        cell.fill = FILL_DARK if index in {10, 11} else FILL_BLUE
        cell.font = FONT_WHITE_BOLD if index in {10, 11} else FONT_BOLD
        cell.alignment = CENTER if index != 11 else LEFT_ALIGN
    cells[9].fill = _status_fill(status)
    cells[9].font = FONT_RED if status in {"Reembolsar", "Parcialmente reembolsado", "Saldo pendente"} else FONT_GREEN
    return cells


def _visual_month_cells(ws, values: list[object], situation: str, displayed_status: str, acumulo_mismatch: bool) -> list[WriteOnlyCell]:
    cells = _plain_cells(ws, values, money_cols={2, 3, 4, 5, 6, 9, 10}, wrap_cols={7, 11})
    fill = _situation_fill(situation)
    if fill:
        for cell in cells:
            cell.fill = fill
    if acumulo_mismatch:
        if not fill:
            for cell in cells:
                cell.fill = FILL_ORANGE
        cells[4].fill = FILL_ORANGE
        cells[5].fill = FILL_ORANGE
        cells[10].fill = FILL_ORANGE
        cells[10].font = FONT_RED
    if situation in {"Desconto indevido", "Saldo negativo"}:
        cells[4].font = FONT_RED
        cells[10].font = FONT_RED
    if displayed_status:
        cells[7].fill = _status_fill(displayed_status)
        cells[7].font = FONT_RED if displayed_status in {"Reembolsar", "Parcialmente reembolsado", "Saldo pendente"} else FONT_GREEN
        cells[7].alignment = CENTER
    if displayed_status in {"Reembolsar", "Parcialmente reembolsado"}:
        cells[8].font = FONT_RED
    if (cells[9].value or 0) > 0:
        cells[9].font = FONT_GREEN
    return cells


def _plain_cells(
    ws,
    values: Iterable[object],
    money_cols: set[int] | None = None,
    wrap_cols: set[int] | None = None,
    date_cols: set[int] | None = None,
) -> list[WriteOnlyCell]:
    money_cols = money_cols or set()
    wrap_cols = wrap_cols or set()
    date_cols = date_cols or set()
    cells: list[WriteOnlyCell] = []
    for index, value in enumerate(values, start=1):
        cell = WriteOnlyCell(ws, value=value)
        if index in money_cols:
            cell.number_format = CURRENCY_FORMAT
        if index in date_cols:
            cell.number_format = DATE_FORMAT
        if index in wrap_cols:
            cell.alignment = LEFT_WRAP
        cells.append(cell)
    return cells


def _status_fill(status: str) -> PatternFill:
    if status == "Reembolsar":
        return FILL_RED
    if status in {"Parcialmente reembolsado", "Saldo pendente"}:
        return FILL_YELLOW
    return FILL_GREEN


def _situation_fill(situation: str) -> PatternFill | None:
    if situation == "Desconto indevido":
        return FILL_RED
    if situation == "Saldo negativo":
        return FILL_YELLOW
    if situation in {"Com saldo a descontar", "Periodo inicial sem historico completo"}:
        return FILL_LIGHT_BLUE
    if situation in {"Afastado - saldo aguardando retorno", "Desconto justificado por afastamento"}:
        return FILL_GREEN
    return None


def _status_order(status: str) -> int:
    if status == "Reembolsar":
        return 0
    if status == "Parcialmente reembolsado":
        return 1
    if status == "Saldo pendente":
        return 2
    if status == "Ja reembolsado":
        return 3
    if "reembolsado" in status:
        return 4
    return 5


def _is_issue_line(person: PersonResult, record) -> bool:
    return person.primeiro_mes_problema is not None and record.month == person.primeiro_mes_problema


def _has_acumulo_sistema_mismatch(record) -> bool:
    return record.acumulo_seguinte_sistema != 0 and record.acumulo_seguinte != record.acumulo_seguinte_sistema


def _display_situation(record, acumulo_mismatch: bool) -> str:
    if not acumulo_mismatch:
        return record.situacao_mes
    if record.situacao_mes == "Ok":
        return "Divergencia acumulado sistema"
    return f"{record.situacao_mes} | Divergencia acumulado sistema"


def _rubricas_detail(record) -> str:
    parts = []
    if record.rubricas_desconto:
        parts.append(record.rubricas_desconto)
    if record.rubricas_boleto_pago:
        parts.append(f"Boleto pago: {record.rubricas_boleto_pago}")
    if record.rubricas_saldo_acumulo:
        parts.append(f"Acumulo informado: {record.rubricas_saldo_acumulo}")
    return " | ".join(parts)


def _set_widths(ws, widths: list[int]) -> None:
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width


def _as_float(value: Decimal) -> float:
    return float(value)
