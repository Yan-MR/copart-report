from __future__ import annotations

import os
import threading
from fnmatch import fnmatch
from pathlib import Path
from tkinter import filedialog, messagebox

try:
    import customtkinter as ctk
except ImportError:  # pragma: no cover - depends on local installation
    ctk = None

try:
    from PIL import Image
except ImportError:  # pragma: no cover - optional logo rendering
    Image = None

from .analysis import analyze_coparticipation
from .excel_report import save_excel_report
from .models import MonthKey
from .utils import default_output_path, parse_month_input

NAVY = "#071A46"
NAVY_DARK = "#04102D"
PANEL = "#112B67"
PANEL_2 = "#0B1F52"
ACCENT = "#2741E7"
ACCENT_HOVER = "#1E34BE"
TEXT = "#FFFFFF"
MUTED = "#B9C7E6"
SUCCESS = "#2BD17E"


if ctk is not None:
    ctk.set_appearance_mode("dark")
    ctk.set_default_color_theme("blue")


class CopartApp(ctk.CTk if ctk is not None else object):
    def __init__(self) -> None:
        if ctk is None:
            raise RuntimeError("customtkinter não está instalado. Rode: pip install -r requirements.txt")

        super().__init__()
        self.title("Conferência de Coparticipação")
        self.geometry("1120x760")
        self.minsize(1040, 700)
        self.configure(fg_color=NAVY)

        icon_path = _find_asset("logo.ico")
        if icon_path:
            try:
                self.iconbitmap(str(icon_path))
            except Exception:
                pass

        self.path_9507 = ctk.StringVar(value=self._default_file("*9507_GERAL*.xlsx") or self._default_file("*9507*.xlsx"))
        self.path_copart = ctk.StringVar(
            value=self._default_file("*Copart Geral*06.2026*.xlsx")
            or self._default_file("*Copart Geral*.xlsx")
            or self._default_file("*copart*.xlsx")
        )
        self.path_afastamento = ctk.StringVar(value=self._default_file("*afast*.xlsx"))
        self.path_reembolsado = ctk.StringVar(value=self._default_file("*reembolsad*.xlsx"))
        self.path_ativos = ctk.StringVar(value=self._default_file("*Ativos*.xlsx"))
        self.path_desligados = ctk.StringVar(value=self._default_file("*Desligados*.xlsx"))
        self.output_dir = ctk.StringVar(value=str(Path.cwd() / "outputs"))
        self.start_month = ctk.StringVar(value="01/2021")
        self.end_month = ctk.StringVar(value="")
        self.status = ctk.StringVar(value="Selecione as bases e gere o relatório.")
        self.progress_text = ctk.StringVar(value="0% concluído")
        self.progress_phase = ctk.StringVar(value="Aguardando início")
        self.last_output_path: Path | None = None
        self._progress_display = 0.0
        self._progress_target = 0.0
        self._progress_running = False
        self._progress_after_id: str | None = None

        self._build_ui()

    def _build_ui(self) -> None:
        shell = ctk.CTkFrame(self, fg_color=NAVY, corner_radius=0)
        shell.pack(fill="both", expand=True, padx=24, pady=22)
        shell.grid_columnconfigure(0, weight=1)
        shell.grid_columnconfigure(1, weight=1)
        shell.grid_rowconfigure(2, weight=1)

        title = ctk.CTkLabel(
            shell,
            text="Conferência de Coparticipação",
            font=ctk.CTkFont(family="Segoe UI", size=28, weight="bold"),
            text_color=TEXT,
        )
        title.grid(row=0, column=0, columnspan=2, pady=(0, 4), sticky="n")

        subtitle = ctk.CTkLabel(
            shell,
            text="Validação de descontos, afastamentos e possíveis reembolsos",
            font=ctk.CTkFont(family="Segoe UI", size=14),
            text_color=MUTED,
        )
        subtitle.grid(row=1, column=0, columnspan=2, pady=(0, 18), sticky="n")

        left = ctk.CTkFrame(shell, fg_color=PANEL, corner_radius=10, border_width=1, border_color=ACCENT)
        left.grid(row=2, column=0, sticky="nsew", padx=(0, 14), pady=(0, 18))
        left.grid_columnconfigure(0, weight=1)
        left.grid_rowconfigure((1, 2, 3, 4, 5, 6), weight=1)

        right = ctk.CTkFrame(shell, fg_color=PANEL_2, corner_radius=10, border_width=1, border_color=ACCENT)
        right.grid(row=2, column=1, sticky="nsew", padx=(14, 0), pady=(0, 18))
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(5, weight=1)

        ctk.CTkLabel(
            left,
            text="1. Planilhas de entrada",
            font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"),
            text_color=TEXT,
        ).grid(row=0, column=0, sticky="w", padx=18, pady=(14, 4))

        self._file_card(left, 1, "Planilha 9507", "Copart enviada", self.path_9507, self._pick_9507)
        self._file_card(left, 2, "Planilha Copart", "Matrícula, nome e rubricas de coparticipação", self.path_copart, self._pick_copart)
        self._file_card(left, 3, "Planilha Afastamentos", "Retornos que justificam desconto acumulado", self.path_afastamento, self._pick_afastamento)
        self._file_card(left, 4, "Planilha Reembolsados", "Rubricas de reembolso ja processadas", self.path_reembolsado, self._pick_reembolsado)
        self._file_card(left, 5, "Base Ativos", "Matrículas que prevalecem como ativas", self.path_ativos, self._pick_ativos)
        self._file_card(left, 6, "Base Desligados", "Histórico usado quando não está em ativos", self.path_desligados, self._pick_desligados)

        ctk.CTkLabel(
            right,
            text="2. Período e saída",
            font=ctk.CTkFont(family="Segoe UI", size=17, weight="bold"),
            text_color=TEXT,
        ).grid(row=0, column=0, sticky="w", padx=18, pady=(18, 10))

        period = ctk.CTkFrame(right, fg_color=NAVY_DARK, corner_radius=8)
        period.grid(row=1, column=0, sticky="ew", padx=18, pady=(0, 14))
        period.grid_columnconfigure((0, 1), weight=1)

        self._period_input(period, 0, "Início", self.start_month)
        self._period_input(period, 1, "Fim (auto)", self.end_month)

        self._file_card(
            right,
            2,
            "Pasta de saída",
            "Destino do relatório final",
            self.output_dir,
            self._pick_output,
            compact=True,
        )

        progress_card = ctk.CTkFrame(right, fg_color=NAVY_DARK, corner_radius=8)
        progress_card.grid(row=3, column=0, sticky="ew", padx=18, pady=(4, 14))
        progress_card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            progress_card,
            text="3. Processamento",
            text_color=TEXT,
            font=ctk.CTkFont(size=14, weight="bold"),
        ).grid(row=0, column=0, sticky="w", padx=12, pady=(12, 4))
        ctk.CTkLabel(
            progress_card,
            textvariable=self.progress_text,
            text_color=MUTED,
            font=ctk.CTkFont(size=12),
        ).grid(row=0, column=1, sticky="e", padx=12, pady=(12, 4))

        self.progress = ctk.CTkProgressBar(progress_card, mode="determinate", progress_color=SUCCESS)
        self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(6, 12))
        self.progress.set(0)
        ctk.CTkLabel(
            progress_card,
            textvariable=self.progress_phase,
            text_color=MUTED,
            anchor="w",
            font=ctk.CTkFont(size=12),
        ).grid(row=2, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 12))

        action_row = ctk.CTkFrame(right, fg_color="transparent")
        action_row.grid(row=4, column=0, sticky="ew", padx=18, pady=(0, 12))
        action_row.grid_columnconfigure((0, 1), weight=1)

        self.generate_button = ctk.CTkButton(
            action_row,
            text="Gerar relatório",
            height=42,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            text_color_disabled="#AFC0F5",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            command=self._generate,
        )
        self.generate_button.grid(row=0, column=0, sticky="ew", padx=(0, 8))

        self.open_button = ctk.CTkButton(
            action_row,
            text="Abrir relatório",
            height=42,
            fg_color="#16A34A",
            hover_color="#15803D",
            state="disabled",
            text_color_disabled="#9CCFB2",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            command=self._open_report,
        )
        self.open_button.grid(row=0, column=1, sticky="ew", padx=(8, 0))

        ctk.CTkLabel(
            right,
            textvariable=self.status,
            wraplength=430,
            justify="left",
            text_color=TEXT,
            font=ctk.CTkFont(family="Segoe UI", size=13),
        ).grid(row=5, column=0, sticky="new", padx=18, pady=(2, 18))

        logo_path = _find_asset("logotipo.png")
        if logo_path and Image is not None:
            logo = _load_ctk_image(logo_path, 190)
            if logo:
                ctk.CTkLabel(shell, image=logo, text="").grid(row=3, column=1, sticky="se", pady=(0, 0))
                self._logo_ref = logo

    def _file_card(self, parent, row: int, title: str, hint: str, variable, command, compact: bool = False) -> None:
        card = ctk.CTkFrame(parent, fg_color=NAVY_DARK, corner_radius=8)
        card.grid(row=row, column=0, sticky="nsew", padx=18, pady=4 if compact else 5)
        card.grid_columnconfigure(0, weight=1)
        card.grid_rowconfigure((0, 1), weight=1)

        header = ctk.CTkFrame(card, fg_color="transparent")
        header.grid(row=0, column=0, columnspan=2, sticky="ew", padx=12, pady=(5, 1))

        ctk.CTkLabel(
            header,
            text=title,
            text_color=TEXT,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")
        ).pack(side="left")

        if hint:
            ctk.CTkLabel(
                header,
                text=f"  •  {hint}",
                text_color=MUTED,
                font=ctk.CTkFont(family="Segoe UI", size=11)
            ).pack(side="left", padx=4)

        entry = ctk.CTkEntry(card, textvariable=variable, height=30, fg_color="#06153C", border_color=ACCENT)
        entry.grid(row=1, column=0, sticky="ew", padx=(12, 8), pady=(0, 8))
        ctk.CTkButton(
            card,
            text="Selecionar",
            width=100,
            height=30,
            fg_color=ACCENT,
            hover_color=ACCENT_HOVER,
            command=command
        ).grid(row=1, column=1, sticky="e", padx=(0, 12), pady=(0, 8))

    def _period_input(self, parent, column: int, label: str, variable) -> None:
        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid(row=0, column=column, sticky="ew", padx=12, pady=14)
        frame.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(frame, text=label, text_color=MUTED).grid(row=0, column=0, sticky="w")
        ctk.CTkEntry(frame, textvariable=variable, height=36, fg_color="#06153C", border_color=ACCENT).grid(
            row=1, column=0, sticky="ew", pady=(6, 0)
        )

    def _pick_9507(self) -> None:
        self._pick_file(self.path_9507)

    def _pick_copart(self) -> None:
        self._pick_file(self.path_copart)

    def _pick_afastamento(self) -> None:
        self._pick_file(self.path_afastamento)

    def _pick_reembolsado(self) -> None:
        self._pick_file(self.path_reembolsado)

    def _pick_ativos(self) -> None:
        self._pick_file(self.path_ativos)

    def _pick_desligados(self) -> None:
        self._pick_file(self.path_desligados)

    def _pick_file(self, variable) -> None:
        path = filedialog.askopenfilename(
            title="Selecione a planilha",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if path:
            variable.set(path)

    def _pick_output(self) -> None:
        path = filedialog.askdirectory(title="Selecione a pasta de saída")
        if path:
            self.output_dir.set(path)

    def _generate(self) -> None:
        self.generate_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.last_output_path = None
        self._progress_display = 0.0
        self._progress_target = 0.0
        self.progress.set(0)
        self.status.set("Preparando geração do relatório...")
        self._set_progress_target(0.03, "Preparando geração")
        self._start_progress_animation()
        thread = threading.Thread(target=self._generate_worker, daemon=True)
        thread.start()

    def _generate_worker(self) -> None:
        try:
            output_path = run_generation(
                path_9507=Path(self.path_9507.get()),
                path_copart=Path(self.path_copart.get()),
                path_afastamento=Path(self.path_afastamento.get()) if self.path_afastamento.get().strip() else None,
                path_reembolsado=Path(self.path_reembolsado.get()) if self.path_reembolsado.get().strip() else None,
                path_ativos=Path(self.path_ativos.get()) if self.path_ativos.get().strip() else None,
                path_desligados=Path(self.path_desligados.get()) if self.path_desligados.get().strip() else None,
                output_dir=Path(self.output_dir.get()),
                start_month_text=self.start_month.get(),
                end_month_text=self.end_month.get(),
                progress_callback=self._worker_progress,
            )
        except Exception as exc:
            self.after(0, self._show_error, exc)
            return
        self.after(0, self._show_success, output_path)

    def _worker_progress(self, fraction: float, message: str) -> None:
        self.after(0, self._set_progress_target, fraction, message)

    def _show_error(self, exc: Exception) -> None:
        self._progress_running = False
        self._set_progress_target(0, "Aguardando início")
        self.generate_button.configure(state="normal")
        self.status.set("Erro ao gerar relatório.")
        messagebox.showerror("Erro", str(exc))

    def _show_success(self, output_path: Path) -> None:
        self.last_output_path = output_path
        self._set_progress_target(1, "Relatório pronto")
        self._progress_running = False
        self.generate_button.configure(state="normal")
        self.open_button.configure(state="normal")
        self.status.set(f"Relatório gerado:\n{output_path}")

    def _open_report(self) -> None:
        if not self.last_output_path or not self.last_output_path.exists():
            messagebox.showwarning("Arquivo não encontrado", "Gere um relatório antes de abrir.")
            return
        os.startfile(self.last_output_path)

    def _set_progress_target(self, fraction: float, text: str | None = None) -> None:
        self._progress_target = max(0.0, min(1.0, fraction))
        self.progress_text.set(f"{round(self._progress_target * 100):.0f}% concluído")
        if text:
            self.progress_phase.set(text)

    def _start_progress_animation(self) -> None:
        if self._progress_after_id is not None:
            try:
                self.after_cancel(self._progress_after_id)
            except Exception:
                pass
            self._progress_after_id = None
        self._progress_running = True
        self._animate_progress()

    def _animate_progress(self) -> None:
        if not self._progress_running and abs(self._progress_display - self._progress_target) < 0.001:
            self.progress.set(self._progress_target)
            self._progress_after_id = None
            return
        delta = self._progress_target - self._progress_display
        self._progress_display += delta * 0.18
        if abs(delta) < 0.003:
            self._progress_display = self._progress_target
        self.progress.set(self._progress_display)
        self._progress_after_id = self.after(25, self._animate_progress)

    def _default_file(self, pattern: str) -> str:
        base = Path.cwd() / "Planilhas Base"
        if not base.exists():
            return ""
        matches = [
            path
            for path in base.rglob("*")
            if path.is_file()
            and fnmatch(path.name.lower(), pattern.lower())
            and path.suffix.lower() in {".xlsx", ".xlsm"}
            and not path.name.startswith("~$")
        ]
        matches.sort(key=_default_file_sort_key)
        return str(matches[0]) if matches else ""


def run_generation(
    path_9507: Path,
    path_copart: Path,
    output_dir: Path,
    start_month_text: str,
    end_month_text: str,
    path_afastamento: Path | None = None,
    path_reembolsado: Path | None = None,
    path_ativos: Path | None = None,
    path_desligados: Path | None = None,
    progress_callback=None,
) -> Path:
    def progress(fraction: float, message: str) -> None:
        if progress_callback:
            progress_callback(fraction, message)

    progress(0.06, "Validando arquivos")
    if not path_9507.exists():
        raise FileNotFoundError(f"Planilha 9507 não encontrada: {path_9507}")
    if not path_copart.exists():
        raise FileNotFoundError(f"Planilha copart não encontrada: {path_copart}")
    if path_afastamento and not path_afastamento.exists():
        raise FileNotFoundError(f"Planilha de afastamentos não encontrada: {path_afastamento}")
    if path_reembolsado and not path_reembolsado.exists():
        raise FileNotFoundError(f"Planilha de reembolsados não encontrada: {path_reembolsado}")
    if path_ativos and not path_ativos.exists():
        raise FileNotFoundError(f"Base de ativos não encontrada: {path_ativos}")
    if path_desligados and not path_desligados.exists():
        raise FileNotFoundError(f"Base de desligados não encontrada: {path_desligados}")

    start_year, start_month = parse_month_input(start_month_text)
    if end_month_text.strip():
        end_year, end_month = parse_month_input(end_month_text)
        end_month_key = MonthKey(end_year, end_month)
    else:
        end_month_key = None
    output_path = default_output_path(output_dir)

    progress(0.14, "Lendo e cruzando as bases")
    result = analyze_coparticipation(
        path_9507=path_9507,
        path_copart=path_copart,
        path_afastamento=path_afastamento,
        path_reembolsado=path_reembolsado,
        path_ativos=path_ativos,
        path_desligados=path_desligados,
        start_month=MonthKey(start_year, start_month),
        end_month=end_month_key,
    )
    progress(0.82, "Montando o arquivo Excel")
    saved_path = save_excel_report(result, output_path)
    progress(0.98, "Finalizando")
    return saved_path


def _find_asset(name: str) -> Path | None:
    roots = [Path.cwd(), Path.cwd() / "assets", Path.cwd() / "Planilhas Base"]
    for root in roots:
        path = root / name
        if path.exists():
            return path
    return None


def _default_file_sort_key(path: Path) -> tuple[int, float, str]:
    normalized_parts = {part.lower() for part in path.parts}
    name = path.name.lower()
    priority = 0
    if "geral" in name:
        priority -= 10
    if "06.2026" in name:
        priority -= 3
    if "export" in name and ("copart" in name or "9507" in name):
        priority += 20
    if "bases novas 2021 pra frente" in normalized_parts:
        priority -= 1
    return (priority, -path.stat().st_mtime, path.name.lower())


def _load_ctk_image(path: Path, target_width: int):
    if Image is None or ctk is None:
        return None
    image = Image.open(path)
    width, height = image.size
    if width <= 0:
        return None
    target_height = max(1, int(height * (target_width / width)))
    return ctk.CTkImage(light_image=image, dark_image=image, size=(target_width, target_height))
