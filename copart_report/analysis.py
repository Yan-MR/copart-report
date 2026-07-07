from __future__ import annotations

import hashlib
import pickle
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook

from .models import AbsencePeriod, AnalysisResult, MonthKey, MonthlyRecord, PersonResult
from .utils import (
    label_month,
    money_to_decimal,
    month_range,
    normalize_header,
    normalize_matricula,
    normalize_rubrica,
    parse_excel_date,
)
from .xlsx_stream import iter_xlsx_sheets

RUBRICAS_DESCONTO = {
    "9CBH": "Saldo Copart.Unimed BH",
    "9CDA": "Saldo Copart.Amil",
    "9CDC": "Saldo Copart.SLM",
    "9CDD": "Saldo Copart.GNDI",
    "9CDE": "Saldo Copart.HVID",
    "9CHP": "Saldo Copart.HapVida",
    "9CND": "Saldo Copart.Notredame",
    "9CPO": "Saldo Coparticipacao Odon",
    "9CQA": "Saldo Copart.BDC",
    "9CSP": "Saldo Copart.Unimed Fesp",
    "3155": "Copart Hapvida",
    "3157": "Copart Notredame",
    "3161": "Copart Unimed Bh",
    "3162": "Copart Unimed Fesp",
    "3234": "Desc CopartMed_Acumulado",
    "3239": "Copart Amil",
    "3250": "Copart Sulamerica",
    "3252": "Copart GNDI",
    "3254": "Copart HVID",
    "3302": "Copart Bradesco",
    "9329": "Copart.Saldo Mes (Boleto)",
    "9330": "Copart VLR Acumul Med",
    "9332": "AssisMed_Boleto Copart Pg",
}
# A planilha Copart Geral e a fonte da lista de rubricas de desconto.
# Este dicionario serve como descricao conhecida; codigos novos entram automaticamente.
RUBRICAS_DESCONTO_IGNORADAS = {"3166"}
# As rubricas 9C detalham saldo por operadora e ficam informativas.
# A 9330 e a fonte contabil do acumulo mes seguinte, nao um desconto de folha.
# Rubrica 3166 e planos IODO (odonto) ficam fora por regra de negocio.
TIPOS_PLANO_IGNORADOS_9507 = {"IODO"}

RUBRICAS_REEMBOLSO = {"2085", "2089", "2090", "2188", "2813"}
RUBRICA_BOLETO_LANCADO = "9329"
RUBRICA_BOLETO_PAGO = "9332"
_ONE_DAY = timedelta(days=1)
CACHE_VERSION = "2026-06-23-boleto-fluxo-mensal-v1"
CACHE_DIR = ".copart_cache"

VALID_ABSENCE_TYPES = {
    normalize_header(value)
    for value in [
        "Acidente de trabalho",
        "Licen.med.paga pelo INSS",
        "Licen.méd.paga pelo INSS",
        "Licença N Rem-Ação Trab.",
        "Licença não remunerada",
        "Licença Sindical Não Rem.",
        "Período de Afastamento",
        "Serviço militar",
        "Susp.Contrato - Cárcere",
        "Susp.Contrato-Ação Jud.",
        "Susp.Contrato-Ap.Inv.B32",
        "Susp.Contrato-Ap.Inv.B92",
        "Susp.Contrato-P.Vitalícia",
        "Susp.Contrato-P.Vitalicia",
        "Suspensão de Contrato",
    ]
}

ALIASES_9507 = {
    "matricula": ["n pessoal", "no pessoal", "nº pessoal", "n° pessoal"],
    "valor": ["valor co participacao", "valor coparticipacao", "valor co-participacao"],
    "tipo_plano": ["tipo plano"],
    "valido_desde": ["valido desde", "válido desde"],
    "valido_ate": ["valido ate", "válido até"],
}

ALIASES_COPART = {
    "matricula": ["n pessoal", "no pessoal", "nº pessoal", "n° pessoal"],
    "nome": ["nome do empregado ou candidato"],
    "periodo": ["para periodo cfp", "para período cfp"],
    "data_pagamento": ["data de pagamento"],
    "rubrica": ["rubrica salarial"],
    "descricao": ["txt descr rubricasalarial", "txt.descr.rubricasalarial"],
    "montante": ["montante"],
}

ALIASES_REEMBOLSO = {
    "matricula": ["n pessoal", "no pessoal", "nÂº pessoal", "nÂ° pessoal"],
    "rubrica": ["rubrica salarial"],
    "montante": ["montante"],
}


def analyze_coparticipation(
    path_9507: Path,
    path_copart: Path,
    start_month: MonthKey,
    end_month: MonthKey | None,
    path_afastamento: Path | None = None,
    path_reembolsado: Path | None = None,
    path_ativos: Path | None = None,
    path_desligados: Path | None = None,
) -> AnalysisResult:
    warnings: list[str] = []

    copart_enviada = _load_9507(path_9507, warnings)
    (
        descontos,
        nomes,
        rubricas_por_mes,
        saldos_acumulo,
        rubricas_saldo_acumulo,
        boletos_lancados,
        boletos_pagos,
        rubricas_boleto_pago,
    ) = _load_copart(path_copart, warnings)
    afastamentos = _load_afastamentos(path_afastamento, warnings) if path_afastamento else {}
    reembolsados = _load_reembolsados(path_reembolsado, warnings) if path_reembolsado else {}
    situacoes_cadastrais = _load_situacoes_cadastrais(path_ativos, path_desligados, warnings)
    if end_month is None:
        end_month = _latest_month(copart_enviada, descontos, saldos_acumulo, boletos_pagos) or start_month
    months = month_range(start_month, end_month)

    matriculas = sorted(
        {key[0] for key in copart_enviada}
        | {key[0] for key in descontos}
        | {key[0] for key in saldos_acumulo}
        | {key[0] for key in boletos_pagos}
        | set(reembolsados),
        key=_sort_key,
    )

    people: list[PersonResult] = []
    for matricula in matriculas:
        nome = nomes.get(matricula, "")
        situacao_cadastral, nome_cadastral, data_desligamento = situacoes_cadastrais.get(matricula, ("Nao encontrado", "", None))
        if not nome and nome_cadastral:
            nome = nome_cadastral
        person_afastamentos = afastamentos.get(matricula, [])
        if not nome and person_afastamentos:
            nome = person_afastamentos[0].nome
        if situacao_cadastral == "Desligado":
            people.append(
                PersonResult(
                    matricula=matricula,
                    nome=nome,
                    situacao_cadastral=situacao_cadastral,
                    data_desligamento=data_desligamento,
                    records=[],
                    total_copart_enviada=Decimal("0.00"),
                    total_desconto=Decimal("0.00"),
                    total_boleto_pago=Decimal("0.00"),
                    saldo_final=Decimal("0.00"),
                    valor_reembolso=Decimal("0.00"),
                    valor_reembolsado=reembolsados.get(matricula, Decimal("0.00")),
                    resultado_final="Desligado",
                    primeiro_mes_problema=None,
                    observacao="Colaborador fora da base de ativos; listado apenas na aba Desligados.",
                    possui_ajuste_afastamento=False,
                    afastamentos=person_afastamentos,
                )
            )
            continue
        records: list[MonthlyRecord] = []
        visual_started = False
        saldo = Decimal("0.00")
        primeiro_mes_problema: MonthKey | None = None
        primeiro_mes_pendente: MonthKey | None = None
        reembolso_acumulado = Decimal("0.00")
        primeiro_ajuste_afastamento: MonthKey | None = None
        detalhe_ajuste_afastamento = ""

        for month in months:
            enviada = copart_enviada.get((matricula, month), Decimal("0.00"))
            desconto = descontos.get((matricula, month), Decimal("0.00"))
            boleto_lancado = boletos_lancados.get((matricula, month), Decimal("0.00"))
            boleto_pago = boletos_pagos.get((matricula, month), Decimal("0.00"))
            saldo_rubrica_acumulo = saldos_acumulo.get((matricula, month), Decimal("0.00"))
            anterior = saldo
            legacy_desconto_sem_base = _is_legacy_discount_without_known_base(month, anterior, enviada)
            desconto_calculo = (
                Decimal("0.00")
                if legacy_desconto_sem_base
                else _pagamento_efetivo_mes(desconto, boleto_lancado, boleto_pago)
            )
            seguinte_calculado = _calcular_acumulo_seguinte(anterior, enviada, desconto_calculo)
            ajuste_afastamento = Decimal("0.00")
            detalhe_afastamento = ""

            afastamento_retorno = _find_return_absence(person_afastamentos, month)
            if desconto_calculo > 0 and legacy_desconto_sem_base:
                seguinte = seguinte_calculado
                situacao = "Periodo inicial sem historico completo"
            elif seguinte_calculado < 0 and desconto_calculo > 0 and afastamento_retorno:
                ajuste_afastamento = abs(seguinte_calculado)
                seguinte = Decimal("0.00")
                detalhe_afastamento = _absence_detail(afastamento_retorno, month)
                situacao = "Desconto justificado por afastamento"
                if primeiro_ajuste_afastamento is None:
                    primeiro_ajuste_afastamento = month
                    detalhe_ajuste_afastamento = detalhe_afastamento
            else:
                seguinte = seguinte_calculado
                situacao = _situacao_mes(enviada, anterior, desconto_calculo, seguinte, person_afastamentos, month)

            if situacao in {"Desconto indevido", "Saldo negativo"} and primeiro_mes_problema is None:
                primeiro_mes_problema = month
            if seguinte > 0 and primeiro_mes_pendente is None:
                primeiro_mes_pendente = month
            if seguinte < 0:
                reembolso_acumulado += abs(seguinte)

            record = MonthlyRecord(
                matricula=matricula,
                nome=nome,
                month=month,
                copart_enviada=enviada,
                acumulo_anterior=anterior,
                desconto=desconto,
                acumulo_seguinte=seguinte,
                situacao_mes=situacao,
                acumulo_seguinte_sistema=saldo_rubrica_acumulo,
                boleto_lancado=boleto_lancado,
                boleto_pago=boleto_pago,
                ajuste_afastamento=ajuste_afastamento,
                detalhe_afastamento=detalhe_afastamento,
                rubricas_desconto=rubricas_por_mes.get((matricula, month), ""),
                rubricas_boleto_pago=rubricas_boleto_pago.get((matricula, month), ""),
                saldo_rubrica_acumulo=saldo_rubrica_acumulo,
                rubricas_saldo_acumulo=rubricas_saldo_acumulo.get((matricula, month), ""),
            )
            if visual_started or _is_visual_record(record):
                visual_started = True
                records.append(record)

            # Saldo negativo significa reembolso devido pela empresa, nao divida do colaborador.
            # Por isso ele nao entra no "Acumulo mes anterior" do mes seguinte.
            saldo = seguinte if seguinte > 0 else Decimal("0.00")

        total_enviada = sum((record.copart_enviada for record in records), Decimal("0.00"))
        total_desconto = sum((record.desconto for record in records), Decimal("0.00"))
        total_boleto_pago = sum((record.boleto_pago for record in records), Decimal("0.00"))
        total_boleto_lancado = sum((record.boleto_lancado for record in records), Decimal("0.00"))
        saldo_colaborador = saldo
        net_position = (saldo_colaborador - reembolso_acumulado).quantize(Decimal("0.01"))
        valor_reembolso = abs(net_position) if net_position < 0 else Decimal("0.00")
        valor_reembolsado = reembolsados.get(matricula, Decimal("0.00"))
        saldo_final = -valor_reembolso if valor_reembolso > 0 else net_position
        resultado_final, observacao = _resultado_final(
            saldo_final,
            valor_reembolso,
            valor_reembolsado,
            primeiro_mes_problema,
            primeiro_mes_pendente,
            primeiro_ajuste_afastamento,
            detalhe_ajuste_afastamento,
            situacao_cadastral,
        )
        if total_boleto_lancado != 0 or total_boleto_pago != 0:
            observacao = _append_boleto_observacao(observacao, total_boleto_lancado, total_boleto_pago)
        if primeiro_mes_problema is None and resultado_final == "Saldo pendente":
            primeiro_mes_problema = primeiro_mes_pendente
        if primeiro_mes_problema is None and saldo_final != 0:
            primeiro_mes_problema = _first_boleto_month(records)

        people.append(
            PersonResult(
                matricula=matricula,
                nome=nome,
                situacao_cadastral=situacao_cadastral,
                data_desligamento=data_desligamento,
                records=records,
                total_copart_enviada=total_enviada,
                total_desconto=total_desconto,
                total_boleto_pago=total_boleto_pago,
                saldo_final=saldo_final,
                valor_reembolso=valor_reembolso,
                valor_reembolsado=valor_reembolsado,
                resultado_final=resultado_final,
                primeiro_mes_problema=primeiro_mes_problema,
                observacao=observacao,
                possui_ajuste_afastamento=primeiro_ajuste_afastamento is not None,
                afastamentos=person_afastamentos,
            )
        )

    return AnalysisResult(
        people=people,
        months=months,
        source_9507=Path(path_9507),
        source_copart=Path(path_copart),
        source_afastamento=Path(path_afastamento) if path_afastamento else None,
        source_reembolsado=Path(path_reembolsado) if path_reembolsado else None,
        source_ativos=Path(path_ativos) if path_ativos else None,
        source_desligados=Path(path_desligados) if path_desligados else None,
        warnings=warnings,
    )


def _load_9507(path: Path, warnings: list[str]) -> dict[tuple[str, MonthKey], Decimal]:
    cached = _load_cache(path, "9507")
    if cached is not None:
        return cached

    values: dict[tuple[str, MonthKey], Decimal] = defaultdict(lambda: Decimal("0.00"))

    for sheet_name, rows in iter_xlsx_sheets(path):
        try:
            header_row = next(rows)
        except StopIteration:
            continue
        headers = _header_map(header_row)
        try:
            cols = _require_columns(headers, ALIASES_9507, f"{path.name}/{sheet_name}")
        except ValueError:
            continue

        for row in rows:
            matricula = normalize_matricula(_cell(row, cols["matricula"]))
            if not matricula:
                continue

            tipo_plano = str(_cell(row, cols["tipo_plano"]) or "").strip().upper()
            if tipo_plano in TIPOS_PLANO_IGNORADOS_9507:
                continue

            period_date = parse_excel_date(_cell(row, cols["valido_desde"])) or parse_excel_date(_cell(row, cols["valido_ate"]))
            if period_date is None:
                warnings.append(f"{path.name}: linha ignorada sem data de vigencia para matricula {matricula}.")
                continue

            month = MonthKey.from_date(period_date)
            value = money_to_decimal(_cell(row, cols["valor"]))
            if value == 0:
                continue
            values[(matricula, month)] += value

        result = dict(values)
        _save_cache(path, "9507", result)
        return result

    raise ValueError(f"Nenhuma aba com layout 9507 foi encontrada em {path.name}.")


def _is_visual_record(record: MonthlyRecord) -> bool:
    return (
        record.copart_enviada != 0
        or record.acumulo_anterior != 0
        or record.desconto != 0
        or record.acumulo_seguinte != 0
        or record.acumulo_seguinte_sistema != 0
        or record.boleto_pago != 0
        or record.saldo_rubrica_acumulo != 0
        or record.ajuste_afastamento != 0
        or record.situacao_mes != "Ok"
    )


def _append_boleto_observacao(observacao: str, boleto_lancado: Decimal, boleto_pago: Decimal) -> str:
    diferenca = (boleto_lancado - boleto_pago).quantize(Decimal("0.01"))
    detalhe = (
        f"Boleto lancado: R$ {_format_money(boleto_lancado)}; "
        f"boleto pago: R$ {_format_money(boleto_pago)}; "
        f"ajuste liquido boleto: R$ {_format_money(diferenca)}."
    )
    return f"{observacao} {detalhe}".strip()


def _first_boleto_month(records: list[MonthlyRecord]) -> MonthKey | None:
    for record in records:
        if record.boleto_lancado != 0 or record.boleto_pago != 0:
            return record.month
    return None


def _is_legacy_discount_period(month: MonthKey) -> bool:
    return MonthKey(2021, 1) <= month <= MonthKey(2021, 6)


def _is_legacy_discount_without_known_base(month: MonthKey, anterior: Decimal, enviada: Decimal) -> bool:
    return _is_legacy_discount_period(month) and (anterior + enviada) <= 0


def _pagamento_efetivo_mes(desconto: Decimal, boleto_lancado: Decimal, boleto_pago: Decimal) -> Decimal:
    return (desconto - boleto_lancado + boleto_pago).quantize(Decimal("0.01"))


def _calcular_acumulo_seguinte(anterior: Decimal, enviada: Decimal, pagamento_efetivo: Decimal) -> Decimal:
    return (anterior + enviada - pagamento_efetivo).quantize(Decimal("0.01"))


def _latest_month(*sources: dict[tuple[str, MonthKey], Decimal]) -> MonthKey | None:
    months = [month for source in sources for _, month in source]
    return max(months) if months else None


def _load_copart(
    path: Path,
    warnings: list[str],
) -> tuple[
    dict[tuple[str, MonthKey], Decimal],
    dict[str, str],
    dict[tuple[str, MonthKey], str],
    dict[tuple[str, MonthKey], Decimal],
    dict[tuple[str, MonthKey], str],
    dict[tuple[str, MonthKey], Decimal],
    dict[tuple[str, MonthKey], Decimal],
    dict[tuple[str, MonthKey], str],
]:
    cached = _load_cache(path, "copart")
    if cached is not None:
        return cached

    descontos: dict[tuple[str, MonthKey], Decimal] = defaultdict(lambda: Decimal("0.00"))
    rubricas: dict[tuple[str, MonthKey], dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: Decimal("0.00")))
    saldos_acumulo: dict[tuple[str, MonthKey], Decimal] = defaultdict(lambda: Decimal("0.00"))
    rubricas_acumulo: dict[tuple[str, MonthKey], dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: Decimal("0.00")))
    boletos_lancados: dict[tuple[str, MonthKey], Decimal] = defaultdict(lambda: Decimal("0.00"))
    boletos_pagos: dict[tuple[str, MonthKey], Decimal] = defaultdict(lambda: Decimal("0.00"))
    rubricas_boleto_pago: dict[tuple[str, MonthKey], dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: Decimal("0.00")))
    rubrica_descricoes = dict(RUBRICAS_DESCONTO)
    nomes: dict[str, str] = {}
    loaded_sheets = 0

    for sheet_name, rows in iter_xlsx_sheets(path):
        try:
            header_row = next(rows)
        except StopIteration:
            continue
        headers = _header_map(header_row)
        try:
            cols = _require_columns(headers, ALIASES_COPART, f"{path.name}/{sheet_name}")
        except ValueError:
            continue
        loaded_sheets += 1

        for row in rows:
            matricula = normalize_matricula(_cell(row, cols["matricula"]))
            if not matricula:
                continue

            nome = str(_cell(row, cols["nome"]) or "").strip()
            if nome and matricula not in nomes:
                nomes[matricula] = nome

            rubrica = normalize_rubrica(_cell(row, cols["rubrica"]))
            if not rubrica or rubrica in RUBRICAS_DESCONTO_IGNORADAS:
                continue
            descricao = str(_cell(row, cols["descricao"]) or "").strip()
            if descricao and rubrica not in rubrica_descricoes:
                rubrica_descricoes[rubrica] = descricao

            month = _discount_month(_cell(row, cols["data_pagamento"]), _cell(row, cols["periodo"]))
            if month is None:
                warnings.append(f"{path.name}/{sheet_name}: desconto ignorado sem data/periodo para matricula {matricula}.")
                continue

            value = money_to_decimal(_cell(row, cols["montante"]))
            if value == 0:
                continue
            key = (matricula, month)
            if _is_rubrica_acumulo_contabil(rubrica):
                saldos_acumulo[key] += value
                rubricas_acumulo[key][rubrica] += value
            elif _is_rubrica_detalhe_acumulo(rubrica):
                rubricas_acumulo[key][rubrica] += value
            elif rubrica == RUBRICA_BOLETO_PAGO:
                boletos_pagos[key] += value
                rubricas_boleto_pago[key][rubrica] += value
            else:
                descontos[key] += value
                rubricas[key][rubrica] += value
                if rubrica == RUBRICA_BOLETO_LANCADO:
                    boletos_lancados[key] += value

    if loaded_sheets == 0:
        raise ValueError(f"Nenhuma aba com layout de Copart foi encontrada em {path.name}.")

    result = (
        dict(descontos),
        nomes,
        _format_rubricas_por_mes(rubricas, rubrica_descricoes),
        dict(saldos_acumulo),
        _format_rubricas_por_mes(rubricas_acumulo, rubrica_descricoes),
        dict(boletos_lancados),
        dict(boletos_pagos),
        _format_rubricas_por_mes(rubricas_boleto_pago, rubrica_descricoes),
    )
    _save_cache(path, "copart", result)
    return result


def _load_reembolsados(path: Path, warnings: list[str]) -> dict[str, Decimal]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        headers = _header_map(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
        cols = _require_columns(headers, ALIASES_REEMBOLSO, path.name)
        values: dict[str, Decimal] = defaultdict(lambda: Decimal("0.00"))

        for row in ws.iter_rows(min_row=2, values_only=True):
            matricula = normalize_matricula(_cell(row, cols["matricula"]))
            if not matricula:
                continue

            if normalize_rubrica(_cell(row, cols["rubrica"])) not in RUBRICAS_REEMBOLSO:
                continue

            values[matricula] += money_to_decimal(_cell(row, cols["montante"]))

        return dict(values)
    finally:
        wb.close()


def _load_afastamentos(path: Path, warnings: list[str]) -> dict[str, list[AbsencePeriod]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        absences: dict[str, list[AbsencePeriod]] = defaultdict(list)

        for row in ws.iter_rows(min_row=2, values_only=True):
            matricula = normalize_matricula(_cell(row, 2))
            if not matricula:
                continue

            tipo = str(_cell(row, 6) or "").strip()
            if normalize_header(tipo) not in VALID_ABSENCE_TYPES:
                continue

            inicio = parse_excel_date(_cell(row, 7))
            fim = parse_excel_date(_cell(row, 8))
            if inicio is None:
                warnings.append(f"{path.name}: afastamento ignorado sem data de inicio para matricula {matricula}.")
                continue
            if fim and fim.year >= 9999:
                fim = None

            absences[matricula].append(
                AbsencePeriod(
                    matricula=matricula,
                    nome=str(_cell(row, 3) or "").strip(),
                    tipo=tipo,
                    inicio=inicio,
                    fim=fim,
                )
            )

        for periods in absences.values():
            periods.sort(key=lambda period: (period.fim or date.max, period.inicio))
        return dict(absences)
    finally:
        wb.close()


def _load_situacoes_cadastrais(
    path_ativos: Path | None,
    path_desligados: Path | None,
    warnings: list[str],
) -> dict[str, tuple[str, str, date | None]]:
    situacoes: dict[str, tuple[str, str, date | None]] = {}
    ativos = _load_matriculas_base(path_ativos, warnings) if path_ativos else {}
    desligados = _load_matriculas_base(path_desligados, warnings, include_leaving_date=True) if path_desligados else {}

    for matricula, (nome, _) in ativos.items():
        situacoes[matricula] = ("Ativo", nome, None)
    for matricula, (nome, data_desligamento) in desligados.items():
        if matricula not in situacoes:
            situacoes[matricula] = ("Desligado", nome, data_desligamento)
    return situacoes


def _load_matriculas_base(
    path: Path,
    warnings: list[str],
    include_leaving_date: bool = False,
) -> dict[str, tuple[str, date | None]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        matricula_col, nome_col = _employee_base_columns(header_row, path.name)
        leaving_col = _optional_column(header_row, ["leaving date"]) if include_leaving_date else None
        values: dict[str, tuple[str, date | None]] = {}

        for row in ws.iter_rows(min_row=2, values_only=True):
            matricula = normalize_matricula(_cell(row, matricula_col))
            if not matricula:
                continue
            nome = str(_cell(row, nome_col) or "").strip() if nome_col is not None else ""
            data_desligamento = parse_excel_date(_cell(row, leaving_col)) if leaving_col is not None else None
            current_nome, current_data = values.get(matricula, ("", None))
            if matricula not in values or _should_replace_employee_row(current_nome, current_data, nome, data_desligamento):
                values[matricula] = (nome or current_nome, data_desligamento or current_data)

        return values
    except StopIteration:
        warnings.append(f"{path.name}: planilha cadastral vazia.")
        return {}
    finally:
        wb.close()


def _discount_month(payment_date_value: Any, periodo_value: Any) -> MonthKey | None:
    payment_date = parse_excel_date(payment_date_value)
    if payment_date:
        return MonthKey.from_date(payment_date).previous()

    periodo = _parse_periodo_cfp(periodo_value)
    if periodo:
        return periodo
    return None


def _parse_periodo_cfp(value: Any) -> MonthKey | None:
    if value is None or value == "":
        return None
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) >= 6:
        year = int(digits[:4])
        month = int(digits[4:6])
        if 1 <= month <= 12:
            return MonthKey(year, month)
    return None


def _situacao_mes(
    enviada: Decimal,
    anterior: Decimal,
    desconto: Decimal,
    seguinte: Decimal,
    afastamentos: list[AbsencePeriod],
    month: MonthKey,
) -> str:
    if desconto == 0 and seguinte > 0 and _is_absent_during_month(afastamentos, month):
        return "Afastado - saldo aguardando retorno"
    if desconto > 0 and enviada == 0 and anterior <= 0:
        return "Desconto indevido"
    if seguinte < 0:
        return "Saldo negativo"
    if seguinte > 0:
        return "Com saldo a descontar"
    return "Ok"


def _resultado_final(
    saldo_final: Decimal,
    valor_reembolso: Decimal,
    valor_reembolsado: Decimal,
    primeiro_mes_problema: MonthKey | None,
    primeiro_mes_pendente: MonthKey | None,
    primeiro_ajuste_afastamento: MonthKey | None,
    detalhe_ajuste_afastamento: str,
    situacao_cadastral: str,
) -> tuple[str, str]:
    if valor_reembolso > 0:
        detalhe = f"Saldo final negativo em {label_month(primeiro_mes_problema)}." if primeiro_mes_problema else "Saldo final negativo."
        if valor_reembolsado >= valor_reembolso:
            return "Ja reembolsado", f"{detalhe} Reembolso encontrado na base: R$ {_format_money(valor_reembolsado)}."
        if valor_reembolsado > 0:
            pendente = (valor_reembolso - valor_reembolsado).quantize(Decimal("0.01"))
            return (
                "Parcialmente reembolsado",
                f"{detalhe} Reembolsado: R$ {_format_money(valor_reembolsado)}; pendente: R$ {_format_money(pendente)}.",
            )
        return "Reembolsar", detalhe
    if valor_reembolsado > 0:
        return "Nada a fazer", f"Reembolso encontrado na base: R$ {_format_money(valor_reembolsado)}; sem saldo negativo pendente no periodo."
    if primeiro_ajuste_afastamento:
        detalhe = detalhe_ajuste_afastamento or f"Desconto concentrado justificado por retorno de afastamento em {label_month(primeiro_ajuste_afastamento)}."
        return "Nada a fazer", detalhe
    if saldo_final > 0:
        detalhe_mes = f" desde {label_month(primeiro_mes_pendente)}" if primeiro_mes_pendente else ""
        detalhe_status = " Colaborador desligado: priorizar validacao, pois nao esta na base de ativos." if situacao_cadastral == "Desligado" else ""
        return "Saldo pendente", f"Saldo de copart a descontar{detalhe_mes}: R$ {_format_money(saldo_final)}.{detalhe_status}"
    return "Nada a fazer", "Sem saldo negativo identificado."


def _find_return_absence(afastamentos: list[AbsencePeriod], month: MonthKey) -> AbsencePeriod | None:
    for period in afastamentos:
        retorno_month = period.retorno_month
        if retorno_month is None:
            continue
        if month in {retorno_month, retorno_month.next()}:
            return period
    return None


def _is_absent_during_month(afastamentos: list[AbsencePeriod], month: MonthKey) -> bool:
    month_start = date(month.year, month.month, 1)
    month_end = _month_end(month)
    for period in afastamentos:
        end = period.fim or date.max
        if period.inicio <= month_end and end >= month_start:
            return True
    return False


def _month_end(month: MonthKey) -> date:
    next_month = month.next()
    return date(next_month.year, next_month.month, 1) - _ONE_DAY


def _absence_detail(period: AbsencePeriod, discount_month: MonthKey) -> str:
    return (
        f"Desconto concentrado justificado por retorno de afastamento em {period.retorno_label} "
        f"({period.tipo}); impacto reconhecido em {label_month(discount_month)}."
    )


def _header_map(header_row: Iterable[Any]) -> dict[str, int]:
    mapped: dict[str, int] = {}
    for index, header in enumerate(header_row):
        key = normalize_header(header)
        if key and key not in mapped:
            mapped[key] = index
    return mapped


def _require_columns(headers: dict[str, int], aliases: dict[str, list[str]], source_name: str) -> dict[str, int]:
    found: dict[str, int] = {}
    for logical_name, names in aliases.items():
        for name in names:
            normalized = normalize_header(name)
            if normalized in headers:
                found[logical_name] = headers[normalized]
                break
        if logical_name not in found:
            available = ", ".join(sorted(headers)[:25])
            raise ValueError(f"Coluna obrigatoria nao encontrada em {source_name}: {logical_name}. Cabecalhos vistos: {available}")
    return found


def _is_rubrica_acumulo_contabil(rubrica: str) -> bool:
    return rubrica == "9330"


def _is_rubrica_detalhe_acumulo(rubrica: str) -> bool:
    return rubrica.startswith("9C")


def _employee_base_columns(header_row: Iterable[Any], source_name: str) -> tuple[int, int | None]:
    normalized = [normalize_header(header) for header in header_row]
    pessoal_cols = [index for index, header in enumerate(normalized) if header in {"no pessoal", "n pessoal"}]
    if not pessoal_cols:
        available = ", ".join(sorted(set(filter(None, normalized)))[:25])
        raise ValueError(f"Coluna obrigatoria nao encontrada em {source_name}: matricula. Cabecalhos vistos: {available}")
    matricula_col = pessoal_cols[0]
    nome_col = pessoal_cols[1] if len(pessoal_cols) > 1 else None
    return matricula_col, nome_col


def _optional_column(header_row: Iterable[Any], aliases: list[str]) -> int | None:
    headers = [normalize_header(header) for header in header_row]
    for alias in aliases:
        normalized = normalize_header(alias)
        if normalized in headers:
            return headers.index(normalized)
    return None


def _should_replace_employee_row(
    current_nome: str,
    current_data: date | None,
    nome: str,
    data_desligamento: date | None,
) -> bool:
    if not current_nome and nome:
        return True
    if data_desligamento and (current_data is None or data_desligamento > current_data):
        return True
    return False


def _format_rubricas_por_mes(
    rubricas: dict[tuple[str, MonthKey], dict[str, Decimal]],
    rubrica_descricoes: dict[str, str],
) -> dict[tuple[str, MonthKey], str]:
    formatted: dict[tuple[str, MonthKey], str] = {}
    for key, values in rubricas.items():
        parts = []
        for code, amount in sorted(values.items()):
            label = rubrica_descricoes.get(code, "Rubrica")
            parts.append(f"{code} {label}: R$ {_format_money(amount)}")
        formatted[key] = "; ".join(parts)
    return formatted


def _load_cache(path: Path, namespace: str):
    cache_path = _cache_path(path, namespace)
    if cache_path is None or not cache_path.exists():
        return None
    try:
        with cache_path.open("rb") as handle:
            return pickle.load(handle)
    except Exception:
        return None


def _save_cache(path: Path, namespace: str, value) -> None:
    cache_path = _cache_path(path, namespace)
    if cache_path is None:
        return
    try:
        cache_path.parent.mkdir(parents=True, exist_ok=True)
        with cache_path.open("wb") as handle:
            pickle.dump(value, handle, protocol=pickle.HIGHEST_PROTOCOL)
    except Exception:
        return


def _cache_path(path: Path, namespace: str) -> Path | None:
    try:
        resolved = path.resolve()
        cwd = Path.cwd().resolve()
        resolved.relative_to(cwd)
    except (OSError, ValueError):
        return None

    try:
        stat = resolved.stat()
    except OSError:
        return None

    payload = f"{CACHE_VERSION}|{namespace}|{resolved}|{stat.st_size}|{stat.st_mtime_ns}"
    digest = hashlib.sha1(payload.encode("utf-8")).hexdigest()
    return cwd / CACHE_DIR / f"{namespace}_{digest}.pkl"


def _cell(row: tuple[Any, ...], index: int) -> Any:
    if index >= len(row):
        return None
    return row[index]


def _format_money(value: Decimal) -> str:
    text = f"{value:,.2f}"
    return text.replace(",", "X").replace(".", ",").replace("X", ".")


def _sort_key(value: str) -> tuple[int, str]:
    if value.isdigit():
        return (0, f"{int(value):012d}")
    return (1, value)
