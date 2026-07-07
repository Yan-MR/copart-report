from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path


@dataclass(frozen=True, order=True)
class MonthKey:
    year: int
    month: int

    @classmethod
    def from_date(cls, value: date) -> "MonthKey":
        return cls(value.year, value.month)

    def previous(self) -> "MonthKey":
        if self.month == 1:
            return MonthKey(self.year - 1, 12)
        return MonthKey(self.year, self.month - 1)

    def next(self) -> "MonthKey":
        if self.month == 12:
            return MonthKey(self.year + 1, 1)
        return MonthKey(self.year, self.month + 1)


@dataclass(frozen=True)
class AbsencePeriod:
    matricula: str
    nome: str
    tipo: str
    inicio: date
    fim: date | None

    @property
    def retorno_month(self) -> MonthKey | None:
        if self.fim is None:
            return None
        return MonthKey.from_date(self.fim)

    @property
    def retorno_label(self) -> str:
        return self.fim.strftime("%d/%m/%Y") if self.fim else "sem retorno informado"


@dataclass
class MonthlyRecord:
    matricula: str
    nome: str
    month: MonthKey
    copart_enviada: Decimal
    acumulo_anterior: Decimal
    desconto: Decimal
    acumulo_seguinte: Decimal
    situacao_mes: str
    acumulo_seguinte_sistema: Decimal = Decimal("0.00")
    boleto_lancado: Decimal = Decimal("0.00")
    boleto_pago: Decimal = Decimal("0.00")
    ajuste_afastamento: Decimal = Decimal("0.00")
    detalhe_afastamento: str = ""
    rubricas_desconto: str = ""
    rubricas_boleto_pago: str = ""
    saldo_rubrica_acumulo: Decimal = Decimal("0.00")
    rubricas_saldo_acumulo: str = ""


@dataclass
class PersonResult:
    matricula: str
    nome: str
    situacao_cadastral: str
    data_desligamento: date | None
    records: list[MonthlyRecord]
    total_copart_enviada: Decimal
    total_desconto: Decimal
    total_boleto_pago: Decimal
    saldo_final: Decimal
    valor_reembolso: Decimal
    valor_reembolsado: Decimal
    resultado_final: str
    primeiro_mes_problema: MonthKey | None
    observacao: str
    possui_ajuste_afastamento: bool = False
    afastamentos: list[AbsencePeriod] | None = None


@dataclass
class AnalysisResult:
    people: list[PersonResult]
    months: list[MonthKey]
    source_9507: Path
    source_copart: Path
    source_afastamento: Path | None
    source_reembolsado: Path | None
    source_ativos: Path | None
    source_desligados: Path | None
    warnings: list[str]
