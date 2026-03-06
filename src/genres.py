"""GENRES - Gestión Dotación SLEP Chinchorro (TUI con Textual)."""

from __future__ import annotations

import asyncio
import datetime
import io
import queue
import sys
import threading
from pathlib import Path
from typing import Optional

from textual import work
from textual.app import App, ComposeResult
from textual.containers import Center, Horizontal, Vertical, VerticalScroll
from textual.screen import Screen
from textual.widgets import (
    Button,
    Checkbox,
    Footer,
    Header,
    Input,
    Label,
    RadioButton,
    RadioSet,
    RichLog,
    Rule,
    Static,
)

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

PROJECT_ROOT = Path(__file__).resolve().parent.parent

# Asegurar que src/ esté en sys.path para imports de backends
_src_dir = str(Path(__file__).resolve().parent)
if _src_dir not in sys.path:
    sys.path.insert(0, _src_dir)


def _default_year() -> int:
    return datetime.date.today().year


# ---------------------------------------------------------------------------
# _QueueStream: redirige writes a una queue para captura de stdout
# ---------------------------------------------------------------------------


class _QueueStream(io.TextIOBase):
    """Falso stream que pone cada línea escrita en una queue."""

    def __init__(self, q: queue.Queue) -> None:
        self._q = q

    def write(self, s: str) -> int:
        if s and s.strip():
            for line in s.replace("\r", "\n").splitlines():
                if line.strip():
                    self._q.put(line)
        return len(s)

    def flush(self) -> None:
        pass


# ---------------------------------------------------------------------------
# OutputPanel: widget que muestra salida en tiempo real
# ---------------------------------------------------------------------------


class OutputPanel(Static):
    """RichLog + timer que drena una queue cada 100ms."""

    def __init__(self, **kwargs) -> None:
        super().__init__(**kwargs)
        self._queue: queue.Queue = queue.Queue()
        self._log: Optional[RichLog] = None

    def compose(self) -> ComposeResult:
        yield RichLog(highlight=True, markup=True, wrap=True, id="output-log")

    def on_mount(self) -> None:
        self._log = self.query_one("#output-log", RichLog)
        self.set_interval(0.1, self._drain)

    @property
    def output_queue(self) -> queue.Queue:
        return self._queue

    def _drain(self) -> None:
        while True:
            try:
                line = self._queue.get_nowait()
                if self._log:
                    self._log.write(line)
            except queue.Empty:
                break

    def clear_output(self) -> None:
        if self._log:
            self._log.clear()
        # Vaciar la queue
        while True:
            try:
                self._queue.get_nowait()
            except queue.Empty:
                break


# ---------------------------------------------------------------------------
# MenuScreen
# ---------------------------------------------------------------------------


class MenuScreen(Screen):
    """Pantalla principal con 6 botones de operaciones."""

    CSS = """
    MenuScreen {
        align: center middle;
    }
    #menu-container {
        width: 60;
        height: auto;
        padding: 1 2;
    }
    #menu-title {
        text-align: center;
        text-style: bold;
        margin-bottom: 1;
    }
    #menu-subtitle {
        text-align: center;
        color: $text-muted;
        margin-bottom: 1;
    }
    .menu-row {
        height: auto;
        margin-bottom: 1;
    }
    .menu-row Button {
        width: 1fr;
        margin: 0 1;
    }
    """

    BINDINGS = [("q", "quit_app", "Salir")]

    def compose(self) -> ComposeResult:
        yield Header(show_clock=True)
        with Center():
            with Vertical(id="menu-container"):
                yield Label("GENRES", id="menu-title")
                yield Label(
                    "Gestión Dotación SLEP Chinchorro", id="menu-subtitle"
                )
                yield Rule()
                with Horizontal(classes="menu-row"):
                    yield Button(
                        "Sincronizar Drive",
                        id="btn-sync",
                        variant="primary",
                    )
                    yield Button(
                        "Consolidado Docentes",
                        id="btn-consolidado-docentes",
                        variant="primary",
                    )
                with Horizontal(classes="menu-row"):
                    yield Button(
                        "Consolidado Jardines",
                        id="btn-consolidado-jardines",
                        variant="primary",
                    )
                    yield Button(
                        "Consolidado Asistentes",
                        id="btn-consolidado-asistentes",
                        variant="primary",
                    )
                with Horizontal(classes="menu-row"):
                    yield Button(
                        "Resoluciones",
                        id="btn-resoluciones",
                        variant="primary",
                    )
                with Horizontal(classes="menu-row"):
                    yield Button(
                        "Backup", id="btn-backup", variant="default"
                    )
                    yield Button(
                        "Verificar Proyecto",
                        id="btn-check",
                        variant="default",
                    )
        yield Footer()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        btn = event.button.id
        if btn == "btn-sync":
            self.app.push_screen(SyncScreen())
        elif btn == "btn-consolidado-docentes":
            self.app.push_screen(ConsolidadoScreen(tipo="docentes"))
        elif btn == "btn-consolidado-jardines":
            self.app.push_screen(ConsolidadoScreen(tipo="jardines"))
        elif btn == "btn-consolidado-asistentes":
            self.app.push_screen(ConsolidadoScreen(tipo="asistentes"))
        elif btn == "btn-resoluciones":
            self.app.push_screen(ResolucionesScreen())
        elif btn == "btn-backup":
            self.app.push_screen(BackupScreen())
        elif btn == "btn-check":
            self.app.push_screen(CheckScreen())

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# SyncScreen
# ---------------------------------------------------------------------------


class SyncScreen(Screen):
    """Sincronización con Google Drive."""

    CSS = """
    SyncScreen {
        layout: vertical;
    }
    #sync-form {
        height: auto;
        padding: 1 2;
    }
    """

    BINDINGS = [("escape", "go_back", "Volver"), ("q", "quit_app", "Salir")]

    def __init__(self) -> None:
        super().__init__()
        self._task_active = False

    def compose(self) -> ComposeResult:
        yield Header(show_clock=True)
        with Vertical(id="sync-form"):
            yield Label("Sincronizar desde Google Drive", classes="screen-title")
            yield Rule()
            with RadioSet(id="sync-category"):
                yield RadioButton("Establecimientos", value=True)
                yield RadioButton("Rurales unidocente")
                yield RadioButton("Jardines")
                yield RadioButton("Todo")
            with Horizontal():
                yield Button("Ejecutar", id="sync-run", variant="success")
                yield Button("Volver", id="sync-back")
        yield OutputPanel(id="sync-output")
        yield Footer()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        if event.button.id == "sync-back":
            self.app.pop_screen()
        elif event.button.id == "sync-run" and not self._task_active:
            self._run_sync()

    @work(thread=True)
    def _run_sync(self) -> None:
        import re
        import subprocess

        self._task_active = True
        self.app.call_from_thread(self._set_button_state, False)
        panel = self.query_one("#sync-output", OutputPanel)
        panel.clear_output()
        q = panel.output_queue

        category_map = {0: "establecimientos", 1: "rurales", 2: "jardines", 3: "todo"}
        idx = self.query_one("#sync-category", RadioSet).pressed_index
        category = category_map.get(idx, "todo")

        script = str(PROJECT_ROOT / "src" / "utils" / "sync_drive_to_local.sh")
        cmd = ["bash", script, category]

        q.put(f"Sincronizando: [bold]{category}[/bold]")
        q.put("")

        # Regex para limpiar códigos ANSI de color
        ansi_re = re.compile(r"\x1b\[[0-9;]*m")

        try:
            proc = subprocess.Popen(
                cmd,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                cwd=str(PROJECT_ROOT),
            )

            # Leer stdout línea a línea en tiempo real
            for line in proc.stdout:
                line = line.rstrip("\n")
                if not line.strip():
                    continue
                clean = ansi_re.sub("", line)
                # Auto-confirmar "¿Deseas continuar? [y/N]"
                if "[y/N]" in clean or "[Y/n]" in clean:
                    q.put(f"{clean} -> y (auto)")
                    proc.stdin.write("y\n")
                    proc.stdin.flush()
                    continue
                q.put(clean)

            proc.wait()

            if proc.returncode == 0:
                q.put("")
                q.put("[green]Sincronización completada.[/green]")
            else:
                q.put("")
                q.put(f"[red]Error (código {proc.returncode})[/red]")
        except Exception as e:
            q.put(f"[red]Error: {e}[/red]")
        finally:
            self._task_active = False
            self.app.call_from_thread(self._set_button_state, True)

    def _set_button_state(self, enabled: bool) -> None:
        self.query_one("#sync-run", Button).disabled = not enabled

    def action_go_back(self) -> None:
        if not self._task_active:
            self.app.pop_screen()

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# ConsolidadoScreen (docentes o jardines)
# ---------------------------------------------------------------------------


class ConsolidadoScreen(Screen):
    """Genera consolidado de docentes o jardines."""

    CSS = """
    ConsolidadoScreen {
        layout: vertical;
    }
    #consolidado-form {
        height: auto;
        padding: 1 2;
    }
    #consolidado-year {
        width: 20;
    }
    """

    BINDINGS = [("escape", "go_back", "Volver"), ("q", "quit_app", "Salir")]

    def __init__(self, tipo: str = "docentes") -> None:
        super().__init__()
        self._tipo = tipo
        self._task_active = False

    def compose(self) -> ComposeResult:
        titles = {
            "docentes": "Consolidado de Docentes",
            "jardines": "Consolidado de Jardines",
            "asistentes": "Consolidado de Asistentes",
        }
        title = titles.get(self._tipo, f"Consolidado de {self._tipo.capitalize()}")
        yield Header(show_clock=True)
        with Vertical(id="consolidado-form"):
            yield Label(title, classes="screen-title")
            yield Rule()
            yield Label("Año:")
            yield Input(
                value=str(_default_year()),
                id="consolidado-year",
                type="integer",
            )
            with Horizontal():
                yield Button("Generar", id="consolidado-run", variant="success")
                yield Button("Volver", id="consolidado-back")
        yield OutputPanel(id="consolidado-output")
        yield Footer()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        if event.button.id == "consolidado-back":
            self.app.pop_screen()
        elif event.button.id == "consolidado-run" and not self._task_active:
            self._run_consolidado()

    @work(thread=True)
    def _run_consolidado(self) -> None:
        self._task_active = True
        self.app.call_from_thread(self._set_button_state, False)
        panel = self.query_one("#consolidado-output", OutputPanel)
        panel.clear_output()

        year_input = self.query_one("#consolidado-year", Input)
        try:
            anio = int(year_input.value)
        except ValueError:
            panel.output_queue.put("[red]Año inválido[/red]")
            self._task_active = False
            self.app.call_from_thread(self._set_button_state, True)
            return

        q = panel.output_queue
        old_stdout, old_stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _QueueStream(q)

        try:
            if self._tipo == "docentes":
                from generador_consolidado_docentes import build_consolidado
            elif self._tipo == "asistentes":
                from generador_consolidado_asistentes import build_consolidado
            else:
                from generador_consolidado_jardines import build_consolidado

            q.put(f"Generando consolidado de {self._tipo} para {anio}...")
            out_path = build_consolidado(PROJECT_ROOT, anio)
            q.put(f"[green]Consolidado generado: {out_path}[/green]")
        except Exception as e:
            q.put(f"[red]Error: {e}[/red]")
        finally:
            sys.stdout, sys.stderr = old_stdout, old_stderr
            self._task_active = False
            self.app.call_from_thread(self._set_button_state, True)

    def _set_button_state(self, enabled: bool) -> None:
        self.query_one("#consolidado-run", Button).disabled = not enabled

    def action_go_back(self) -> None:
        if not self._task_active:
            self.app.pop_screen()

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# ResolucionesScreen
# ---------------------------------------------------------------------------


class ResolucionesScreen(Screen):
    """Genera resoluciones DOCX/PDF."""

    CSS = """
    ResolucionesScreen {
        layout: vertical;
    }
    #resoluciones-form {
        height: auto;
        padding: 1 2;
    }
    .res-input {
        width: 20;
    }
    """

    BINDINGS = [("escape", "go_back", "Volver"), ("q", "quit_app", "Salir")]

    def __init__(self) -> None:
        super().__init__()
        self._task_active = False

    def compose(self) -> ComposeResult:
        yield Header(show_clock=True)
        with Vertical(id="resoluciones-form"):
            yield Label("Generar Resoluciones", classes="screen-title")
            yield Rule()
            yield Label("Modo:")
            with RadioSet(id="res-mode"):
                yield RadioButton("Dry-run (vista previa)", value=True)
                yield RadioButton("Solo DOCX")
                yield RadioButton("DOCX + PDF")
            with Horizontal():
                yield Label("Límite filas: ")
                yield Input(
                    placeholder="sin límite",
                    id="res-limit",
                    classes="res-input",
                )
            with Horizontal():
                yield Label("Job ID: ")
                yield Input(
                    placeholder="todos",
                    id="res-job",
                    classes="res-input",
                )
            yield Checkbox("Omitir existentes", id="res-skip-existing")
            yield Checkbox("Mantener DOCX", id="res-keep-docx")
            with Horizontal():
                yield Button("Ejecutar", id="res-run", variant="success")
                yield Button("Volver", id="res-back")
        yield OutputPanel(id="res-output")
        yield Footer()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        if event.button.id == "res-back":
            self.app.pop_screen()
        elif event.button.id == "res-run" and not self._task_active:
            self._run_resoluciones()

    @work(thread=True)
    def _run_resoluciones(self) -> None:
        self._task_active = True
        self.app.call_from_thread(self._set_button_state, False)
        panel = self.query_one("#res-output", OutputPanel)
        panel.clear_output()

        # Construir argv
        argv: list[str] = []

        mode_idx = self.query_one("#res-mode", RadioSet).pressed_index
        if mode_idx == 0:
            argv.append("--dry-run")
        elif mode_idx == 1:
            argv.extend(["--pdf-backend", "none"])
        # mode_idx == 2: DOCX + PDF (default, no extra flags)

        limit_val = self.query_one("#res-limit", Input).value.strip()
        if limit_val:
            argv.extend(["--limit", limit_val])

        job_val = self.query_one("#res-job", Input).value.strip()
        if job_val:
            argv.extend(["--job", job_val])

        if self.query_one("#res-skip-existing", Checkbox).value:
            argv.append("--skip-existing")

        if self.query_one("#res-keep-docx", Checkbox).value:
            argv.append("--keep-docx")

        q = panel.output_queue
        old_stdout, old_stderr = sys.stdout, sys.stderr
        sys.stdout = sys.stderr = _QueueStream(q)

        try:
            from generar_resoluciones import main as res_main

            q.put(f"Ejecutando resoluciones con: {' '.join(argv) or '(default)'}...")
            res_main(argv)
            q.put("[green]Resoluciones completadas.[/green]")
        except SystemExit as e:
            if e.code and e.code != 0:
                q.put(f"[red]Finalizó con código {e.code}[/red]")
            else:
                q.put("[green]Resoluciones completadas.[/green]")
        except Exception as e:
            q.put(f"[red]Error: {e}[/red]")
        finally:
            sys.stdout, sys.stderr = old_stdout, old_stderr
            self._task_active = False
            self.app.call_from_thread(self._set_button_state, True)

    def _set_button_state(self, enabled: bool) -> None:
        self.query_one("#res-run", Button).disabled = not enabled

    def action_go_back(self) -> None:
        if not self._task_active:
            self.app.pop_screen()

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# BackupScreen
# ---------------------------------------------------------------------------


class BackupScreen(Screen):
    """Backup de datos del proyecto."""

    CSS = """
    BackupScreen {
        layout: vertical;
    }
    #backup-form {
        height: auto;
        padding: 1 2;
    }
    #backup-days {
        width: 20;
    }
    """

    BINDINGS = [("escape", "go_back", "Volver"), ("q", "quit_app", "Salir")]

    def __init__(self) -> None:
        super().__init__()
        self._task_active = False

    def compose(self) -> ComposeResult:
        yield Header(show_clock=True)
        with Vertical(id="backup-form"):
            yield Label("Backup de Datos", classes="screen-title")
            yield Rule()
            yield Checkbox("Comprimir (ZIP)", id="backup-compress")
            with Horizontal():
                yield Label("Días retención: ")
                yield Input(value="30", id="backup-days", type="integer")
            with Horizontal():
                yield Button("Ejecutar backup", id="backup-run", variant="success")
                yield Button("Listar backups", id="backup-list", variant="default")
                yield Button("Volver", id="backup-back")
        yield OutputPanel(id="backup-output")
        yield Footer()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        if event.button.id == "backup-back":
            self.app.pop_screen()
        elif event.button.id == "backup-run" and not self._task_active:
            self._run_backup(list_only=False)
        elif event.button.id == "backup-list" and not self._task_active:
            self._run_backup(list_only=True)

    @work(thread=True)
    def _run_backup(self, list_only: bool = False) -> None:
        self._task_active = True
        self.app.call_from_thread(self._set_buttons_state, False)
        panel = self.query_one("#backup-output", OutputPanel)
        panel.clear_output()

        script = str(PROJECT_ROOT / "src" / "utils" / "backup_data.py")
        cmd = [sys.executable, script]

        if list_only:
            cmd.append("--list")
        else:
            if self.query_one("#backup-compress", Checkbox).value:
                cmd.append("--compress")
            days = self.query_one("#backup-days", Input).value.strip()
            if days:
                cmd.extend(["--keep-days", days])

        self._run_subprocess(cmd, panel.output_queue)
        self._task_active = False
        self.app.call_from_thread(self._set_buttons_state, True)

    def _set_buttons_state(self, enabled: bool) -> None:
        self.query_one("#backup-run", Button).disabled = not enabled
        self.query_one("#backup-list", Button).disabled = not enabled

    def _run_subprocess(self, cmd: list, q: queue.Queue) -> None:
        import subprocess

        try:
            proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                cwd=str(PROJECT_ROOT),
            )
            for line in proc.stdout:
                line = line.rstrip("\n")
                if line:
                    q.put(line)
            proc.wait()
            if proc.returncode == 0:
                q.put("[green]Operación completada.[/green]")
            else:
                q.put(f"[red]Error (código {proc.returncode})[/red]")
        except Exception as e:
            q.put(f"[red]Error: {e}[/red]")

    def action_go_back(self) -> None:
        if not self._task_active:
            self.app.pop_screen()

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# CheckScreen
# ---------------------------------------------------------------------------


class CheckScreen(Screen):
    """Verifica proyecto y configuración rclone."""

    CSS = """
    CheckScreen {
        layout: vertical;
    }
    #check-header {
        height: auto;
        padding: 1 2;
    }
    """

    BINDINGS = [("escape", "go_back", "Volver"), ("q", "quit_app", "Salir")]

    def __init__(self) -> None:
        super().__init__()
        self._task_active = False

    def compose(self) -> ComposeResult:
        yield Header(show_clock=True)
        with Vertical(id="check-header"):
            yield Label("Verificar Proyecto", classes="screen-title")
            yield Rule()
        yield OutputPanel(id="check-output")
        yield Footer()

    def on_mount(self) -> None:
        self._run_checks()

    @work(thread=True)
    def _run_checks(self) -> None:
        self._task_active = True
        panel = self.query_one("#check-output", OutputPanel)
        panel.clear_output()
        q = panel.output_queue

        import subprocess

        # 1. check_project.py
        q.put("[bold]== Verificando proyecto ==[/bold]")
        check_py = str(PROJECT_ROOT / "check_project.py")
        try:
            proc = subprocess.Popen(
                [sys.executable, check_py],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                cwd=str(PROJECT_ROOT),
            )
            for line in proc.stdout:
                line = line.rstrip("\n")
                if line:
                    q.put(line)
            proc.wait()
        except Exception as e:
            q.put(f"[red]Error ejecutando check_project.py: {e}[/red]")

        # 2. check_rclone_setup.sh
        q.put("")
        q.put("[bold]== Verificando rclone ==[/bold]")
        check_sh = str(PROJECT_ROOT / "src" / "utils" / "check_rclone_setup.sh")
        try:
            proc = subprocess.Popen(
                ["bash", check_sh],
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                cwd=str(PROJECT_ROOT),
            )
            for line in proc.stdout:
                line = line.rstrip("\n")
                if line:
                    q.put(line)
            proc.wait()
        except Exception as e:
            q.put(f"[red]Error ejecutando check_rclone_setup.sh: {e}[/red]")

        q.put("")
        q.put("[green]Verificación completada.[/green]")
        self._task_active = False

    def action_go_back(self) -> None:
        if not self._task_active:
            self.app.pop_screen()

    def action_quit_app(self) -> None:
        self.app.exit()


# ---------------------------------------------------------------------------
# GenresApp
# ---------------------------------------------------------------------------


class GenresApp(App):
    """GENRES - Gestión Dotación SLEP Chinchorro."""

    TITLE = "GENRES"
    SUB_TITLE = "Gestión Dotación SLEP Chinchorro"

    CSS = """
    Screen {
        background: $surface;
    }
    .screen-title {
        text-style: bold;
        margin-bottom: 0;
    }
    OutputPanel {
        height: 1fr;
        border: solid $primary;
        margin: 0 1 1 1;
    }
    #output-log {
        height: 1fr;
    }
    Horizontal {
        height: auto;
        margin-top: 1;
    }
    Horizontal Button {
        margin-right: 1;
    }
    RadioSet {
        height: auto;
        margin-bottom: 1;
    }
    Checkbox {
        height: auto;
        margin-bottom: 1;
    }
    """

    BINDINGS = [("q", "quit", "Salir")]

    def on_mount(self) -> None:
        self.push_screen(MenuScreen())


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def main() -> None:
    app = GenresApp()
    app.run()


if __name__ == "__main__":
    main()
