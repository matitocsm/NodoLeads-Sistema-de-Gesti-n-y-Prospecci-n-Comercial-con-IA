"""
app.py — NodoLeads · NodoConsultores
Aplicación desktop para generación de leads comerciales en Chile.
Interfaz PySide6 con pipeline en background (Google Maps → Web → SII → Excel maestro).
"""

# ──────────────────────────────────────────────────────────────────────────────
# Script-runner: cuando pipeline.py llama [sys.executable, "scrape_maps.py", ...]
# sys.executable ES este .exe. Detectamos el .py como primer arg y lo ejecutamos
# via runpy en lugar de abrir la GUI (evita que abran múltiples ventanas).
# DEBE ir antes de cualquier import pesado/Qt.
# ──────────────────────────────────────────────────────────────────────────────
import sys
import os

def _maybe_run_as_script() -> bool:
    if not getattr(sys, 'frozen', False):
        return False
    if len(sys.argv) < 2:
        return False
    script_arg = sys.argv[1]
    if not (script_arg.endswith('.py') and os.path.isfile(script_arg)):
        return False

    # En apps frozen con console=False, sys.stdout/stderr son None.
    # Cuando PipelineWorker lanzó este proceso con stdout=PIPE, fd 1 sí existe:
    # lo envolvemos para que sys.stdout.reconfigure() y print() funcionen.
    # write_through=True → cada write pasa directo al fd sin buffering adicional.
    import io
    if sys.stdout is None:
        try:
            sys.stdout = io.TextIOWrapper(
                io.open(1, 'wb', closefd=False),
                encoding='utf-8', errors='replace', write_through=True,
            )
        except Exception:
            sys.stdout = io.StringIO()
    if sys.stderr is None:
        try:
            sys.stderr = io.TextIOWrapper(
                io.open(2, 'wb', closefd=False),
                encoding='utf-8', errors='replace', write_through=True,
            )
        except Exception:
            sys.stderr = sys.stdout

    # Parchear print() para que siempre haga flush (garantiza output en pipes)
    import builtins as _builtins
    _orig_print = _builtins.print
    def _flushing_print(*args, **kwargs):
        kwargs.setdefault('flush', True)
        _orig_print(*args, **kwargs)
    _builtins.print = _flushing_print

    # Asegurar que los módulos del bundle son importables
    meipass = getattr(sys, '_MEIPASS', '')
    if meipass and meipass not in sys.path:
        sys.path.insert(0, meipass)

    # Agregar site-packages del Python que tiene playwright instalado.
    # Playwright está en Python 3.13; el build usa Python 3.14 que no lo tiene.
    # Buscamos dinámicamente dónde está playwright.exe y derivamos el site-packages.
    try:
        import subprocess as _sp
        _res = _sp.run(["where", "playwright"], capture_output=True, text=True, timeout=5)
        if _res.returncode == 0:
            from pathlib import Path as _Path2
            _playwright_exe = _res.stdout.strip().split('\n')[0].strip()
            _site = str(_Path2(_playwright_exe).parent.parent / "Lib" / "site-packages")
            if _site not in sys.path:
                sys.path.insert(0, _site)
    except Exception:
        pass

    # Desplazar argv: el script pasa a ser argv[0]
    sys.argv = sys.argv[1:]
    import runpy
    import traceback as _tb_mod
    _script_failed = False
    try:
        runpy.run_path(script_arg, run_name='__main__')
    except SystemExit as _e:
        # Propagar el código de salida del script
        sys.exit(_e.code if _e.code is not None else 0)
    except Exception:
        _script_failed = True
        _tb_str = _tb_mod.format_exc()
        try:
            sys.stderr.write(_tb_str)
            sys.stderr.flush()
        except Exception:
            pass
        # Guardar en debug.log junto al .exe para diagnóstico
        try:
            from pathlib import Path as _Path
            _log = _Path(sys.executable).parent / "debug.log"
            with open(_log, 'a', encoding='utf-8') as _f:
                _f.write(f"\n=== {script_arg} ===\n{_tb_str}\n")
        except Exception:
            pass

    # Salir con código 1 si el script falló, 0 si completó normalmente
    sys.exit(1 if _script_failed else 0)


if _maybe_run_as_script():
    sys.exit(0)

# A partir de aquí, carga normal de la GUI
import json
import re
import subprocess
import platform
import unicodedata
from datetime import datetime
from pathlib import Path


def _slugify(text: str) -> str:
    text = text.lower()
    text = "".join(c for c in unicodedata.normalize("NFD", text)
                   if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]+", "_", text).strip("_")

from PySide6.QtCore import (
    Qt, QThread, Signal, QSize, QTimer, QEvent,
)
from PySide6.QtGui import (
    QPixmap, QIcon, QFont, QColor, QPalette, QFontDatabase,
    QStandardItemModel, QStandardItem,
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGridLayout, QLabel, QComboBox, QPushButton, QProgressBar,
    QTextEdit, QTabWidget, QTableWidget, QTableWidgetItem,
    QHeaderView, QGroupBox, QSizePolicy, QMessageBox, QFrame,
    QAbstractItemView, QStatusBar, QSpacerItem,
)

# ─── Paths ───────────────────────────────────────────────────────────────────
# Frozen: recursos en _MEIPASS (temp de extracción), datos de usuario junto al .exe
if getattr(sys, 'frozen', False):
    _RES  = Path(sys._MEIPASS)           # tools/, app_data/, Imagenes/
    _DATA = Path(sys.executable).parent  # .tmp/, Leads_NodoConsultores.xlsx
else:
    _RES  = Path(__file__).parent
    _DATA = Path(__file__).parent

TOOLS_DIR    = _RES  / "tools"
TMP_DIR      = _DATA / ".tmp"
MASTER_EXCEL = _DATA / "Leads_NodoConsultores.xlsx"
HISTORY_FILE = TMP_DIR / "search_history.json"
LOGO_PATH    = _RES  / "Imagenes" / "NODO_icon.png"
ICON_PATH    = _DATA / ".tmp" / "nodo_icon.ico"

# ─── Geodata ─────────────────────────────────────────────────────────────────
from app_data.chile_geodata import (
    TODAS_LAS_REGIONES, REGIONES_COMUNAS, TODAS_LAS_COMUNAS_GLOBAL,
    get_comunas, build_search_location,
)

# ─── Colores NodoConsultores — tema claro/sobrio ─────────────────────────────
# Fondo blanco con acento cobre del ícono NODO: #C4956A
C_BG         = "#F4F6F8"   # Gris muy claro (fondo principal)
C_CARD       = "#FFFFFF"   # Blanco puro (cards / panels)
C_ACCENT     = "#C4956A"   # Cobre NodoConsultores (acento)
C_BTN        = "#C4956A"   # Cobre (botón acción)
C_BTN_STOP   = "#C0503A"   # Rojo terracota (detener)
C_BTN_HOVER  = "#D4A87A"   # Cobre claro hover
C_TEXT       = "#1A2B38"   # Navy oscuro (texto principal)
C_TEXT2      = "#607A8E"   # Gris azulado (texto secundario)
C_LOG_BG     = "#F0F4F7"   # Fondo log (gris muy suave)
C_LOG_TEXT   = "#3A5060"   # Texto log (navy medio)
C_BORDER     = "#DDE3EA"   # Borde suave
C_PROGRESS   = "#C4956A"   # Barra de progreso (cobre)
C_ROW_ALT    = "#F5F8FB"   # Fila alternada tabla
C_SEL        = "#C4956A"   # Selección tabla

APP_QSS = f"""
/* ═══ Base ═══════════════════════════════════════════════════════════════ */
QMainWindow, QWidget {{
    background-color: {C_BG};
    color: {C_TEXT};
    font-family: "Segoe UI", Arial, sans-serif;
    font-size: 13px;
}}

/* ═══ Tabs ════════════════════════════════════════════════════════════════ */
QTabWidget::pane {{
    border: 1px solid {C_BORDER};
    background-color: {C_BG};
    border-radius: 4px;
}}
QTabBar::tab {{
    background-color: {C_CARD};
    color: {C_TEXT2};
    padding: 9px 24px;
    border: 1px solid {C_BORDER};
    border-bottom: none;
    border-top-left-radius: 6px;
    border-top-right-radius: 6px;
    font-size: 13px;
    margin-right: 2px;
}}
QTabBar::tab:selected {{
    background-color: {C_ACCENT};
    color: {C_TEXT};
    font-weight: 600;
}}
QTabBar::tab:hover:!selected {{
    background-color: #EAF0F5;
    color: {C_TEXT};
}}

/* ═══ GroupBox ════════════════════════════════════════════════════════════ */
QGroupBox {{
    border: 1px solid {C_BORDER};
    border-radius: 6px;
    margin-top: 14px;
    padding: 10px;
    background-color: {C_CARD};
    font-size: 12px;
    color: {C_TEXT2};
}}
QGroupBox::title {{
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 0 6px;
    color: {C_ACCENT};
    font-size: 12px;
    font-weight: 600;
}}

/* ═══ Labels ══════════════════════════════════════════════════════════════ */
QLabel {{
    color: {C_TEXT};
    background: transparent;
}}
QLabel#labelSub {{
    color: {C_TEXT2};
    font-size: 11px;
}}

/* ═══ ComboBox ════════════════════════════════════════════════════════════ */
QComboBox {{
    background-color: {C_CARD};
    color: {C_TEXT};
    border: 1px solid {C_BORDER};
    border-radius: 5px;
    padding: 6px 10px;
    font-size: 13px;
    min-height: 28px;
}}
QComboBox:hover {{
    border-color: {C_ACCENT};
}}
QComboBox:focus {{
    border-color: {C_ACCENT};
    outline: none;
}}
QComboBox::drop-down {{
    border: none;
    width: 24px;
}}
QComboBox::down-arrow {{
    image: none;
    border-left: 5px solid transparent;
    border-right: 5px solid transparent;
    border-top: 6px solid {C_ACCENT};
    width: 0;
    height: 0;
    margin-right: 6px;
}}
QComboBox QAbstractItemView {{
    background-color: {C_CARD};
    color: {C_TEXT};
    border: 1px solid {C_ACCENT};
    selection-background-color: transparent;
    selection-color: {C_TEXT};
    outline: none;
    padding: 4px;
}}
QComboBox QAbstractItemView::indicator {{
    width: 15px;
    height: 15px;
    margin: 2px 6px 2px 2px;
    border: 2px solid {C_BORDER};
    border-radius: 3px;
    background-color: {C_CARD};
}}
QComboBox QAbstractItemView::indicator:checked {{
    background-color: {C_ACCENT};
    border-color: {C_ACCENT};
    image: none;
}}
QComboBox QAbstractItemView::indicator:unchecked:hover {{
    border-color: {C_ACCENT};
}}

/* ═══ Buttons ═════════════════════════════════════════════════════════════ */
QPushButton {{
    background-color: {C_BTN};
    color: #1B2A4A;
    border: none;
    border-radius: 6px;
    padding: 9px 24px;
    font-size: 13px;
    font-weight: 700;
    min-width: 140px;
    min-height: 36px;
}}
QPushButton:hover {{
    background-color: {C_BTN_HOVER};
}}
QPushButton:pressed {{
    background-color: #E09015;
}}
QPushButton:disabled {{
    background-color: #D8DDE3;
    color: #A0AABB;
}}
QPushButton#btnStop {{
    background-color: {C_BTN_STOP};
    color: white;
}}
QPushButton#btnStop:hover {{
    background-color: #C0392B;
}}
QPushButton#btnStop:disabled {{
    background-color: #D8DDE3;
    color: #A0AABB;
}}
QPushButton#btnSecondary {{
    background-color: {C_CARD};
    color: {C_TEXT2};
    border: 1px solid {C_BORDER};
    font-weight: 500;
}}
QPushButton#btnSecondary:hover {{
    background-color: #EAF0F5;
    color: {C_TEXT};
    border-color: {C_ACCENT};
}}

/* ═══ ProgressBar ═════════════════════════════════════════════════════════ */
QProgressBar {{
    background-color: #E8EDF2;
    border: 1px solid {C_BORDER};
    border-radius: 5px;
    height: 16px;
    text-align: center;
    color: {C_TEXT};
    font-size: 11px;
    font-weight: 600;
}}
QProgressBar::chunk {{
    background-color: {C_PROGRESS};
    border-radius: 4px;
}}

/* ═══ TextEdit (log) ══════════════════════════════════════════════════════ */
QTextEdit {{
    background-color: {C_LOG_BG};
    color: {C_LOG_TEXT};
    border: 1px solid {C_BORDER};
    border-radius: 5px;
    font-family: "Consolas", "Courier New", monospace;
    font-size: 11px;
    padding: 6px;
}}

/* ═══ Table ═══════════════════════════════════════════════════════════════ */
QTableWidget {{
    background-color: {C_CARD};
    color: {C_TEXT};
    border: 1px solid {C_BORDER};
    border-radius: 4px;
    gridline-color: {C_BORDER};
    font-size: 12px;
}}
QTableWidget::item {{
    padding: 6px 8px;
    border: none;
}}
QTableWidget::item:alternate {{
    background-color: {C_ROW_ALT};
}}
QTableWidget::item:selected {{
    background-color: {C_SEL};
    color: white;
}}
QHeaderView::section {{
    background-color: #E8EDF2;
    color: {C_TEXT};
    padding: 7px 8px;
    border: none;
    border-right: 1px solid {C_BORDER};
    border-bottom: 1px solid {C_BORDER};
    font-weight: 600;
    font-size: 12px;
}}

/* ═══ Scrollbars ══════════════════════════════════════════════════════════ */
QScrollBar:vertical {{
    background-color: {C_CARD};
    width: 10px;
    border-radius: 5px;
}}
QScrollBar::handle:vertical {{
    background-color: {C_ACCENT};
    border-radius: 5px;
    min-height: 24px;
    opacity: 0.6;
}}
QScrollBar::handle:vertical:hover {{
    background-color: {C_ACCENT};
}}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0;
}}
QScrollBar:horizontal {{
    background-color: {C_CARD};
    height: 8px;
    border-radius: 4px;
}}
QScrollBar::handle:horizontal {{
    background-color: {C_BORDER};
    border-radius: 4px;
}}

/* ═══ StatusBar ═══════════════════════════════════════════════════════════ */
QStatusBar {{
    background-color: {C_CARD};
    color: {C_TEXT2};
    border-top: 1px solid {C_BORDER};
    font-size: 11px;
}}

/* ═══ Frame separador ═════════════════════════════════════════════════════ */
QFrame[frameShape="4"], QFrame[frameShape="5"] {{
    color: {C_BORDER};
}}
"""

# ─── SII Cache Path helper ───────────────────────────────────────────────────

def _sii_cache_path() -> Path:
    candidates = [
        _DATA / ".tmp" / "sii_cache.sqlite",
        _RES  / ".tmp" / "sii_cache.sqlite",
    ]
    for c in candidates:
        if c.exists():
            return c
    return candidates[0]


SII_CACHE_PATH = _sii_cache_path()


# ─── Worker Thread ────────────────────────────────────────────────────────────

class SiiCacheWorker(QThread):
    """Ejecuta build_sii_cache.py como subprocess y emite progreso."""
    log      = Signal(str)
    finished = Signal(bool, int)   # (éxito, total_empresas)

    def run(self):
        py  = sys.executable
        cmd = [py, str(TOOLS_DIR / "build_sii_cache.py"), "--tmp-dir", str(TMP_DIR)]
        try:
            proc = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace",
                bufsize=1,
                cwd=str(_RES),
            )
            total = 0
            for raw_line in proc.stdout:
                line = raw_line.rstrip()
                if line:
                    self.log.emit(line)
                if "empresas" in line and "✓" in line:
                    try:
                        # Línea: "✓ Caché SII listo: 3,216,095 empresas"
                        for part in line.split():
                            cleaned = part.replace(",", "").replace(".", "")
                            if cleaned.isdigit() and len(cleaned) > 4:
                                total = int(cleaned)
                                break
                    except Exception:
                        pass
            proc.wait()
            self.finished.emit(proc.returncode == 0, total)
        except Exception as e:
            self.log.emit(f"[ERROR] {e}")
            self.finished.emit(False, 0)


class CheckableComboBox(QComboBox):
    """QComboBox desplegable con checkboxes de selección múltiple.
    El ítem 0 siempre es 'Todas …' y actúa como toggle-all."""

    selectionChanged = Signal()

    def __init__(self, placeholder="Selecciona...", parent=None):
        super().__init__(parent)
        self.setEditable(True)
        self.lineEdit().setReadOnly(True)
        self.lineEdit().setPlaceholderText(placeholder)
        self._model = QStandardItemModel(self)
        self.setModel(self._model)
        self._updating = False
        # Interceptar clicks en el viewport para no cerrar el popup al marcar
        self.view().viewport().installEventFilter(self)

    def eventFilter(self, obj, event):
        if obj == self.view().viewport() and event.type() == QEvent.MouseButtonRelease:
            idx = self.view().indexAt(event.pos())
            if idx.isValid():
                item = self._model.itemFromIndex(idx)
                new = Qt.Unchecked if item.checkState() == Qt.Checked else Qt.Checked
                self._updating = True
                item.setCheckState(new)
                if idx.row() == 0:  # "Todas" → sincronizar todos
                    for i in range(1, self._model.rowCount()):
                        self._model.item(i).setCheckState(new)
                self._updating = False
                self._refresh_display()
                self.selectionChanged.emit()
                return True  # no cerrar popup
        return super().eventFilter(obj, event)

    def populate(self, items, label_todas="Todas"):
        self._updating = True
        self._model.clear()
        for text in [label_todas] + list(items):
            it = QStandardItem(text)
            it.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            it.setData(Qt.Unchecked, Qt.CheckStateRole)
            self._model.appendRow(it)
        self._updating = False
        self.lineEdit().setText("")

    def _refresh_display(self):
        checked = self.get_checked()
        n = len(checked)
        total = self._model.rowCount() - 1
        if n == 0:
            self.lineEdit().setText("")
        elif total > 0 and n == total:
            self.lineEdit().setText(self._model.item(0).text())
        elif n == 1:
            self.lineEdit().setText(checked[0])
        elif n == 2:
            self.lineEdit().setText(f"{checked[0]}, {checked[1]}")
        else:
            self.lineEdit().setText(f"{checked[0]}, {checked[1]} (+{n - 2} más)")

    def get_checked(self):
        return [
            self._model.item(i).text()
            for i in range(1, self._model.rowCount())
            if self._model.item(i).checkState() == Qt.Checked
        ]


class PipelineWorker(QThread):
    """Ejecuta pipeline.py en un subprocess y emite señales para la UI."""

    progress   = Signal(int)    # 0–100
    log        = Signal(str)    # línea de texto para el log
    step       = Signal(str)    # descripción del paso actual
    finished   = Signal(bool, int)  # (éxito, total_registros)

    # Mapeo de marcadores en stdout → porcentaje
    STEP_MARKS = [
        ("PASO: Scraping Google Maps",           5),
        ("PASO: Enriquecimiento",                30),
        ("PASO: Cruce SII",                      60),
        ("PASO: Limpieza",                       75),
        ("PASO: Exportar",                       85),
        ("PASO: Combinar",                       92),
        ("PIPELINE COMPLETADO",                  100),
    ]

    STEP_LABELS = {
        "PASO: Scraping Google Maps": "Buscando negocios en Google Maps…",
        "PASO: Enriquecimiento":      "Extrayendo emails y redes sociales…",
        "PASO: Cruce SII":            "Cruzando con nómina del SII…",
        "PASO: Limpieza":             "Limpiando y normalizando datos…",
        "PASO: Exportar":             "Generando Excel…",
        "PASO: Combinar":             "Fusionando en archivo maestro…",
        "PIPELINE COMPLETADO":        "¡Proceso completado!",
    }

    def __init__(self, ciudades: list, master_file: str, use_cached: set = None):
        """
        ciudades:   lista de tuplas (ciudad_maps, comuna_sii)
        use_cached: set de ciudad_maps que deben usar datos existentes sin reprocesar
        """
        super().__init__()
        self.ciudades = ciudades
        self.master_file = master_file
        self.use_cached = use_cached or set()
        self._process = None
        self._abort = False

    def _run_one_city(self, ciudad: str, comuna: str,
                      city_idx: int, city_total: int) -> int:
        """
        Ejecuta el pipeline para una ciudad.
        Mapea el progreso 0-100% del pipeline al rango de esta ciudad
        dentro del progreso global.
        Retorna el total de registros del master al finalizar.
        """
        # Rango de progreso global que le corresponde a esta ciudad
        base = int(100 * city_idx / city_total)
        top  = int(100 * (city_idx + 1) / city_total)
        span = top - base  # puntos porcentuales disponibles

        prefix = f"[{city_idx+1}/{city_total}]"
        self.log.emit(f"\n{'━'*55}")
        self.log.emit(f"  {prefix} {ciudad}")
        self.log.emit(f"{'━'*55}\n")
        self.step.emit(f"{prefix} Iniciando — {ciudad.split(',')[0].strip()}…")
        self.progress.emit(base + 1)

        py = sys.executable
        cmd = [
            py, str(TOOLS_DIR / "pipeline.py"),
            "--ciudad", ciudad,
            "--comuna", comuna,
            "--master-file", self.master_file,
        ]
        if ciudad in self.use_cached:
            cmd.append("--use-cached")
        self.log.emit(f"$ {' '.join(cmd)}\n")

        total_records = 0
        queries_total = 70
        queries_done  = 0
        current_raw   = 0   # % crudo del pipeline (0-100)

        try:
            self._process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                cwd=str(_RES),
            )

            for raw_line in self._process.stdout:
                if self._abort:
                    self._process.terminate()
                    return total_records

                line = raw_line.rstrip()
                if not line:
                    continue
                self.log.emit(line)

                # — Paso principal → progreso global mapeado —
                for marker, raw_pct in self.STEP_MARKS:
                    if marker in line:
                        current_raw = raw_pct
                        global_pct = base + int(span * raw_pct / 100)
                        self.progress.emit(global_pct)
                        label = self.STEP_LABELS.get(marker, "")
                        if label:
                            self.step.emit(f"{prefix} {label}")
                        break

                # — Progreso granular scraping —
                if "Categorías:" in line:
                    try:
                        queries_total = int(line.split("Categorías:")[1].split("queries")[0].strip())
                    except Exception:
                        queries_total = 70
                if "Buscando:" in line and current_raw < 30:
                    queries_done += 1
                    raw_est = min(5 + int(24 * queries_done / max(queries_total, 1)), 29)
                    self.progress.emit(base + int(span * raw_est / 100))

                # — Progreso granular enriquecimiento —
                if "[" in line and "/" in line and "] " in line and 30 <= current_raw < 60:
                    try:
                        part = line.split("[")[1].split("]")[0]
                        done_e, total_e = map(int, part.split("/"))
                        raw_e = min(30 + int(29 * done_e / max(total_e, 1)), 59)
                        self.progress.emit(base + int(span * raw_e / 100))
                    except Exception:
                        pass

                # — Total de registros —
                if "Registros finales:" in line:
                    try:
                        total_records = int(line.split("Registros finales:")[1].strip())
                    except Exception:
                        pass
                if "Total master:" in line:
                    try:
                        total_records = int(
                            line.split("Total master:")[1].split("registros")[0].strip().replace(",", "")
                        )
                    except Exception:
                        pass

            self._process.wait()

        except Exception as e:
            self.log.emit(f"\n[ERROR INTERNO] {e}")

        return total_records

    def run(self):
        total = len(self.ciudades)
        last_records = 0

        for i, (ciudad, comuna) in enumerate(self.ciudades):
            if self._abort:
                self.log.emit("\n[DETENIDO POR EL USUARIO]")
                self.finished.emit(False, last_records)
                return
            last_records = self._run_one_city(ciudad, comuna, i, total)

        if self._abort:
            self.finished.emit(False, last_records)
        else:
            self.progress.emit(100)
            n_cities = total
            self.log.emit(f"\n{'#'*55}")
            self.log.emit(f"  BATCH COMPLETADO — {n_cities} ciudad(es) procesada(s)")
            self.log.emit(f"  Total master: {last_records:,} registros")
            self.log.emit(f"{'#'*55}\n")
            self.finished.emit(True, last_records)

    def stop(self):
        self._abort = True
        if self._process and self._process.poll() is None:
            self._process.terminate()


# ─── History helpers ──────────────────────────────────────────────────────────

def load_history() -> list[dict]:
    if not HISTORY_FILE.exists():
        return []
    try:
        with open(HISTORY_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def save_history(entries: list[dict]) -> None:
    TMP_DIR.mkdir(exist_ok=True)
    with open(HISTORY_FILE, "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False, indent=2)


def add_history_entry(region: str, comuna: str, ciudad: str,
                      n_nuevos: int, n_actualizados: int) -> None:
    entries = load_history()
    entries.insert(0, {
        "fecha": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "region": region,
        "comuna": comuna,
        "ciudad": ciudad,
        "nuevos": n_nuevos,
        "actualizados": n_actualizados,
    })
    save_history(entries[:500])  # conservar últimas 500 entradas


# ─── Header widget ────────────────────────────────────────────────────────────

class HeaderWidget(QWidget):

    @staticmethod
    def _load_logo_transparent(path: Path, size: int = 56) -> "QPixmap":
        """Carga el logo PNG y elimina su fondo blanco/claro dejándolo transparente."""
        try:
            import io
            from PIL import Image
            img = Image.open(str(path)).convert("RGBA")
            data = img.getdata()
            new_data = []
            for r, g, b, a in data:
                # Píxeles blancos/casi blancos → transparentes
                if r > 220 and g > 220 and b > 220:
                    new_data.append((r, g, b, 0))
                else:
                    new_data.append((r, g, b, a))
            img.putdata(new_data)
            buf = io.BytesIO()
            img.save(buf, format="PNG")
            pix = QPixmap()
            pix.loadFromData(buf.getvalue())
        except Exception:
            pix = QPixmap(str(path))
        return pix.scaled(size, size, Qt.KeepAspectRatio, Qt.SmoothTransformation)

    def __init__(self, parent=None):
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(16)

        # Logo — eliminar fondo blanco del PNG para integrar con el fondo de la app
        self.logo_label = QLabel()
        self.logo_label.setAlignment(Qt.AlignVCenter | Qt.AlignHCenter)
        self.logo_label.setStyleSheet("background: transparent;")
        if LOGO_PATH.exists():
            pix = self._load_logo_transparent(LOGO_PATH)
            self.logo_label.setPixmap(pix)
        self.logo_label.setFixedSize(60, 60)
        layout.addWidget(self.logo_label)

        # Separator line
        line = QFrame()
        line.setFrameShape(QFrame.VLine)
        line.setStyleSheet(f"color: {C_BORDER};")
        layout.addWidget(line)

        # Titles
        title_layout = QVBoxLayout()
        title_layout.setSpacing(2)

        lbl_title = QLabel("NodoLeads")
        lbl_title.setStyleSheet(
            f"color: {C_TEXT}; font-size: 22px; font-weight: 700;"
            f"letter-spacing: 1px; background: transparent;"
        )
        title_layout.addWidget(lbl_title)

        lbl_sub = QLabel("Generador de Prospectos Comerciales · NodoConsultores")
        lbl_sub.setStyleSheet(f"color: {C_TEXT2}; font-size: 11px; background: transparent;")
        title_layout.addWidget(lbl_sub)

        layout.addLayout(title_layout)
        layout.addStretch()

        # Version tag
        lbl_v = QLabel("v3.0")
        lbl_v.setStyleSheet(
            f"color: {C_ACCENT}; font-size: 11px; font-weight: 600;"
            f"background: #FDF6EF; border: 1px solid {C_ACCENT};"
            f"border-radius: 4px; padding: 2px 8px;"
        )
        layout.addWidget(lbl_v)

        # Fondo unificado: mismo C_BG que la app para que el logo no "flote"
        self.setStyleSheet(
            f"background-color: {C_BG};"
            f"border-bottom: 2px solid {C_ACCENT};"
        )
        self.setFixedHeight(80)


# ─── Tab: Búsqueda ────────────────────────────────────────────────────────────

class BusquedaTab(QWidget):
    # Se emite al completar una búsqueda exitosa con (nuevos, actualizados)
    search_done = Signal(str, str, str, int, int)  # region, comuna, ciudad, nuevos, actualizados

    def __init__(self, parent=None):
        super().__init__(parent)
        self._worker: PipelineWorker | None = None
        self._updating_dropdowns = False   # guardia anti-re-entrancia
        self._setup_ui()

    def _setup_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 16, 16, 16)
        outer.setSpacing(12)

        # ── Área de búsqueda ───────────────────────────────────────────────
        grp_area = QGroupBox("Área de búsqueda")
        grid = QGridLayout(grp_area)
        grid.setSpacing(10)
        grid.setContentsMargins(14, 18, 14, 14)

        grid.addWidget(QLabel("Región:"), 0, 0)
        self.cmb_region = QComboBox()
        self.cmb_region.addItems(TODAS_LAS_REGIONES)
        self.cmb_region.setMinimumWidth(280)
        grid.addWidget(self.cmb_region, 0, 1)

        grid.addWidget(QLabel("Comunas:"), 1, 0)
        self.cmb_comunas = CheckableComboBox("Selecciona comunas...")
        self.cmb_comunas.setMinimumWidth(280)
        grid.addWidget(self.cmb_comunas, 1, 1)

        grid.addWidget(QLabel("Ciudades:"), 2, 0)
        self.cmb_ciudades = CheckableComboBox("Selecciona ciudades...")
        self.cmb_ciudades.setMinimumWidth(280)
        grid.addWidget(self.cmb_ciudades, 2, 1)

        lbl_help = QLabel(
            "  Selecciona Región → marca comunas → confirma ciudades a procesar"
        )
        lbl_help.setObjectName("labelSub")
        lbl_help.setStyleSheet(f"color: {C_TEXT2}; font-size: 11px; font-style: italic;")
        grid.addWidget(lbl_help, 3, 0, 1, 2)

        outer.addWidget(grp_area)

        # ── Progreso ──────────────────────────────────────────────────────
        grp_prog = QGroupBox("Estado del proceso")
        grp_prog.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        prog_layout = QVBoxLayout(grp_prog)
        prog_layout.setSpacing(8)
        prog_layout.setContentsMargins(14, 18, 14, 14)

        self.lbl_step = QLabel("Estado: Listo para iniciar")
        self.lbl_step.setStyleSheet(
            f"color: {C_ACCENT}; font-size: 13px; font-weight: 600;"
        )
        prog_layout.addWidget(self.lbl_step)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("%p%")
        self.progress_bar.setFixedHeight(18)
        prog_layout.addWidget(self.progress_bar)

        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMinimumHeight(220)
        self.log_text.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.log_text.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOn)
        self.log_text.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        # Fuente monoespaciada para mejor legibilidad del log
        from PySide6.QtGui import QFontDatabase
        mono = QFontDatabase.systemFont(QFontDatabase.FixedFont)
        mono.setPointSize(9)
        self.log_text.setFont(mono)
        prog_layout.addWidget(self.log_text, stretch=1)

        outer.addWidget(grp_prog, stretch=1)

        # ── Botones ────────────────────────────────────────────────────────
        btn_row = QHBoxLayout()
        btn_row.setSpacing(12)

        self.btn_start = QPushButton("▶  Iniciar búsqueda")
        self.btn_stop  = QPushButton("■  Detener")
        self.btn_stop.setObjectName("btnStop")
        self.btn_stop.setEnabled(False)

        btn_row.addStretch()
        btn_row.addWidget(self.btn_start)
        btn_row.addWidget(self.btn_stop)

        outer.addLayout(btn_row)

        # ── Señales ────────────────────────────────────────────────────────
        self.cmb_region.currentTextChanged.connect(self._on_region_changed)
        self.cmb_comunas.selectionChanged.connect(self._on_comunas_changed)
        self.btn_start.clicked.connect(self._start_pipeline)
        self.btn_stop.clicked.connect(self._stop_pipeline)

        # Inicializar comunas
        self._on_region_changed(self.cmb_region.currentText())

    # ── Cascada Region → Comunas → Ciudades ──────────────────────────────

    def _on_region_changed(self, region: str):
        try:
            if region == "Todas las regiones":
                comunas = sorted(TODAS_LAS_COMUNAS_GLOBAL)
            else:
                comunas = sorted(REGIONES_COMUNAS.get(region, []))
            self.cmb_comunas.populate(comunas, "Todas las comunas")
            self.cmb_ciudades.populate([], "Todas las ciudades")
        except Exception as e:
            print(f"[_on_region_changed] {e}")

    def _on_comunas_changed(self):
        try:
            checked = self.cmb_comunas.get_checked()
            ciudades = [f"{c.title()}, Chile" for c in checked]
            self.cmb_ciudades.populate(ciudades, "Todas las ciudades")
            # Auto-seleccionar todas las ciudades
            for i in range(self.cmb_ciudades._model.rowCount()):
                self.cmb_ciudades._model.item(i).setCheckState(Qt.Checked)
            self.cmb_ciudades._refresh_display()
        except Exception as e:
            print(f"[_on_comunas_changed] {e}")

    # ── Pipeline control ──────────────────────────────────────────────────

    def _start_pipeline(self):
        region = self.cmb_region.currentText()

        # Leer ciudades seleccionadas en cmb_ciudades
        cities_checked = self.cmb_ciudades.get_checked()
        if not cities_checked:
            QMessageBox.warning(self, "Sin ciudades seleccionadas",
                                "Selecciona al menos una comuna y luego una ciudad.")
            return

        all_cities = []
        for ciudad_str in cities_checked:
            # "Linares, Chile" → comuna = "LINARES"
            commune = ciudad_str.split(",")[0].strip().upper()
            all_cities.append((ciudad_str, commune))

        # Detectar ciudades con datos existentes en .tmp
        TMP_DIR.mkdir(exist_ok=True)
        cached_cities = []
        for ciudad_str, _ in all_cities:
            slug = _slugify(ciudad_str)
            clean_file = TMP_DIR / f"clean_{slug}.json"
            if clean_file.exists():
                cached_cities.append(ciudad_str)

        # Si hay ciudades con datos previos, preguntar qué hacer
        use_cached: set = set()
        if cached_cities:
            lista = "\n".join(f"  • {c.split(',')[0].strip()}" for c in cached_cities)
            msg = QMessageBox(self)
            msg.setWindowTitle("Datos existentes encontrados")
            msg.setText(
                f"Las siguientes ciudades ya tienen datos procesados:\n\n{lista}\n\n"
                "¿Qué deseas hacer?"
            )
            btn_reprocess = msg.addButton("Reprocesar desde cero", QMessageBox.ButtonRole.AcceptRole)
            btn_keep      = msg.addButton("Conservar datos y solo fusionar en master", QMessageBox.ButtonRole.RejectRole)
            msg.setDefaultButton(btn_reprocess)
            msg.exec()
            if msg.clickedButton() == btn_keep:
                use_cached = set(cached_cities)

        # Limpiar log y barra
        self.log_text.clear()
        self.progress_bar.setValue(0)
        self.lbl_step.setText("Estado: Iniciando…")
        self.lbl_step.setStyleSheet(f"color: {C_ACCENT}; font-size: 13px; font-weight: 600;")

        self.btn_start.setEnabled(False)
        self.btn_stop.setEnabled(True)

        self._current_region = region
        self._current_comuna = all_cities[0][1]
        self._current_ciudad = all_cities[0][0]

        n = len(all_cities)
        if n > 1:
            self._append_log(
                f"Modo batch: {n} ciudades a procesar\n"
                + "\n".join(f"  {i+1}. {c}" for i, (c, _) in enumerate(all_cities))
            )

        self._worker = PipelineWorker(
            ciudades=all_cities,
            master_file=str(MASTER_EXCEL),
            use_cached=use_cached,
        )
        self._worker.progress.connect(self.progress_bar.setValue)
        self._worker.log.connect(self._append_log)
        self._worker.step.connect(self._update_step)
        self._worker.finished.connect(self._on_pipeline_finished)
        self._worker.start()

    def _stop_pipeline(self):
        if self._worker and self._worker.isRunning():
            self.lbl_step.setText("Estado: Deteniendo…")
            self.lbl_step.setStyleSheet(
                f"color: {C_BTN_STOP}; font-size: 13px; font-weight: 600;"
            )
            self._worker.stop()
        self.btn_stop.setEnabled(False)

    def _append_log(self, line: str):
        self.log_text.append(line)
        # Auto-scroll al final solo si el usuario ya estaba al final
        sb = self.log_text.verticalScrollBar()
        if sb.value() >= sb.maximum() - 40:
            sb.setValue(sb.maximum())

    def _update_step(self, text: str):
        self.lbl_step.setText(f"Estado: {text}")

    def _on_pipeline_finished(self, success: bool, total: int):
        self.btn_start.setEnabled(True)
        self.btn_stop.setEnabled(False)

        if success:
            self.lbl_step.setText(
                f"Estado: ✓ Proceso completado — {total:,} registros en archivo maestro"
            )
            self.lbl_step.setStyleSheet(
                f"color: #5CDB95; font-size: 13px; font-weight: 600;"
            )
            self.progress_bar.setValue(100)
            QMessageBox.information(
                self,
                "Proceso completado",
                f"¡Búsqueda finalizada exitosamente!\n\n"
                f"• Ciudad: {self._current_ciudad}\n"
                f"• Registros totales en master: {total:,}\n"
                f"• Archivo: {MASTER_EXCEL.name}\n\n"
                "Puedes revisar el historial en la pestaña 'Historial'.",
            )
            # Estimar nuevos/actualizados desde el log
            n_new = n_upd = 0
            log_content = self.log_text.toPlainText()
            for ln in log_content.splitlines():
                if "Nuevos:" in ln:
                    try:
                        n_new = int(ln.split("Nuevos:")[1].strip().replace(",", ""))
                    except Exception:
                        pass
                if "Actualizados:" in ln:
                    try:
                        n_upd = int(ln.split("Actualizados:")[1].strip().replace(",", ""))
                    except Exception:
                        pass
            self.search_done.emit(
                self._current_region, self._current_comuna,
                self._current_ciudad, n_new, n_upd
            )
        else:
            self.lbl_step.setText("Estado: El proceso fue detenido o falló")
            self.lbl_step.setStyleSheet(
                f"color: {C_BTN_STOP}; font-size: 13px; font-weight: 600;"
            )


# ─── Tab: Historial ───────────────────────────────────────────────────────────

class HistorialTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self._setup_ui()
        self.refresh()

    def _setup_ui(self):
        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 16, 16, 16)
        outer.setSpacing(12)

        # ── Base de datos SII ─────────────────────────────────────────────
        grp_sii = QGroupBox("Base de datos SII")
        sii_layout = QVBoxLayout(grp_sii)
        sii_layout.setContentsMargins(14, 18, 14, 14)
        sii_layout.setSpacing(8)

        self.lbl_sii_status = QLabel("Verificando…")
        self.lbl_sii_status.setStyleSheet(f"color: {C_TEXT}; font-size: 13px; font-weight: 600;")
        sii_layout.addWidget(self.lbl_sii_status)

        self.lbl_sii_info = QLabel("")
        self.lbl_sii_info.setStyleSheet(f"color: {C_TEXT2}; font-size: 11px; font-family: Consolas, monospace;")
        sii_layout.addWidget(self.lbl_sii_info)

        self.sii_progress = QProgressBar()
        self.sii_progress.setRange(0, 0)   # indeterminado
        self.sii_progress.setVisible(False)
        self.sii_progress.setFixedHeight(8)
        sii_layout.addWidget(self.sii_progress)

        self.sii_log = QTextEdit()
        self.sii_log.setReadOnly(True)
        self.sii_log.setVisible(False)
        self.sii_log.setFixedHeight(100)
        self.sii_log.setFont(QFont("Consolas", 10))
        self.sii_log.setStyleSheet(
            f"background: {C_LOG_BG}; color: {C_LOG_TEXT}; border-radius: 4px;"
        )
        sii_layout.addWidget(self.sii_log)

        sii_btn_row = QHBoxLayout()
        self.btn_build_sii = QPushButton("⚙  Preparar base SII")
        self.btn_build_sii.setObjectName("btnSecondary")
        self.btn_build_sii.setMinimumWidth(200)
        sii_btn_row.addWidget(self.btn_build_sii)
        sii_btn_row.addStretch()
        sii_layout.addLayout(sii_btn_row)

        outer.addWidget(grp_sii)

        # ── Info archivo maestro ──────────────────────────────────────────
        grp_master = QGroupBox("Archivo maestro de leads")
        master_layout = QVBoxLayout(grp_master)
        master_layout.setContentsMargins(14, 18, 14, 14)
        master_layout.setSpacing(8)

        self.lbl_master_path = QLabel("Ruta: —")
        self.lbl_master_path.setStyleSheet(
            f"color: {C_TEXT2}; font-size: 11px; font-family: Consolas, monospace;"
        )
        master_layout.addWidget(self.lbl_master_path)

        self.lbl_master_info = QLabel("Total registros: —  |  Última actualización: —")
        self.lbl_master_info.setStyleSheet(
            f"color: {C_TEXT}; font-size: 13px; font-weight: 600;"
        )
        master_layout.addWidget(self.lbl_master_info)

        btn_row = QHBoxLayout()
        self.btn_open_master = QPushButton("📂  Abrir archivo")
        self.btn_open_folder = QPushButton("📁  Abrir carpeta")
        self.btn_open_master.setObjectName("btnSecondary")
        self.btn_open_folder.setObjectName("btnSecondary")
        self.btn_open_master.setMinimumWidth(160)
        self.btn_open_folder.setMinimumWidth(160)
        btn_row.addWidget(self.btn_open_master)
        btn_row.addWidget(self.btn_open_folder)
        btn_row.addStretch()

        self.btn_refresh = QPushButton("↻  Actualizar")
        self.btn_refresh.setObjectName("btnSecondary")
        btn_row.addWidget(self.btn_refresh)

        master_layout.addLayout(btn_row)
        outer.addWidget(grp_master)

        # ── Historial de búsquedas ────────────────────────────────────────
        grp_hist = QGroupBox("Historial de búsquedas realizadas")
        hist_layout = QVBoxLayout(grp_hist)
        hist_layout.setContentsMargins(14, 18, 14, 14)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels([
            "Fecha", "Región", "Comuna / Área",
            "Ciudad buscada", "Nuevos", "Actualizados",
        ])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(4, QHeaderView.ResizeToContents)
        self.table.horizontalHeader().setSectionResizeMode(5, QHeaderView.ResizeToContents)
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        hist_layout.addWidget(self.table)

        outer.addWidget(grp_hist)

        # ── Señales ────────────────────────────────────────────────────────
        self.btn_open_master.clicked.connect(self._open_master)
        self.btn_open_folder.clicked.connect(self._open_folder)
        self.btn_refresh.clicked.connect(self.refresh)
        self.btn_build_sii.clicked.connect(self._build_sii_cache)
        self._sii_worker = None

    def _refresh_sii_status(self):
        cache = _sii_cache_path()
        if cache.exists():
            try:
                import sqlite3, os
                conn = sqlite3.connect(str(cache))
                total = conn.execute("SELECT COUNT(*) FROM empresas").fetchone()[0]
                conn.close()
                mtime = datetime.fromtimestamp(os.path.getmtime(str(cache)))
                self.lbl_sii_status.setText("✓  Base SII lista")
                self.lbl_sii_status.setStyleSheet(f"color: {C_ACCENT}; font-size: 13px; font-weight: 700;")
                self.lbl_sii_info.setText(
                    f"Ruta: {cache}\n"
                    f"{total:,} empresas  |  Generado: {mtime.strftime('%Y-%m-%d %H:%M')}"
                )
                self.btn_build_sii.setText("↻  Regenerar base SII")
            except Exception:
                self.lbl_sii_status.setText("⚠  Error leyendo caché")
                self.lbl_sii_status.setStyleSheet(f"color: #F5A623; font-size: 13px; font-weight: 700;")
                self.lbl_sii_info.setText(str(cache))
                self.btn_build_sii.setText("⚙  Preparar base SII")
        else:
            self.lbl_sii_status.setText("⚠  Base SII no preparada  —  el cruce SII será lento")
            self.lbl_sii_status.setStyleSheet(f"color: #F5A623; font-size: 13px; font-weight: 700;")
            self.lbl_sii_info.setText("Haz clic en 'Preparar base SII' una vez antes de buscar.")
            self.btn_build_sii.setText("⚙  Preparar base SII")

    def _build_sii_cache(self):
        if self._sii_worker and self._sii_worker.isRunning():
            return
        self.btn_build_sii.setEnabled(False)
        self.sii_log.clear()
        self.sii_log.setVisible(True)
        self.sii_progress.setVisible(True)
        self.lbl_sii_status.setText("Construyendo base SII…")
        self.lbl_sii_status.setStyleSheet(f"color: {C_TEXT2}; font-size: 13px; font-weight: 600;")

        self._sii_worker = SiiCacheWorker()
        self._sii_worker.log.connect(lambda msg: self.sii_log.append(msg))
        self._sii_worker.finished.connect(self._on_sii_done)
        self._sii_worker.start()

    def _on_sii_done(self, ok: bool, total: int):
        self.sii_progress.setVisible(False)
        self.btn_build_sii.setEnabled(True)
        if ok:
            self.sii_log.append(f"\n✓ Completado — {total:,} empresas indexadas")
        else:
            self.sii_log.append("\n[ERROR] El proceso falló — revisa el log")
        self._refresh_sii_status()

    def refresh(self):
        """Actualiza info del master y tabla de historial."""
        self._refresh_sii_status()
        # Master info
        if MASTER_EXCEL.exists():
            self.lbl_master_path.setText(f"Ruta: {MASTER_EXCEL}")
            try:
                import pandas as pd
                df = pd.read_excel(MASTER_EXCEL, dtype=str)
                n = len(df)
                mtime = datetime.fromtimestamp(MASTER_EXCEL.stat().st_mtime)
                self.lbl_master_info.setText(
                    f"Total registros: {n:,}  |  "
                    f"Última modificación: {mtime.strftime('%Y-%m-%d %H:%M')}"
                )
            except Exception:
                self.lbl_master_info.setText("Total registros: (error leyendo archivo)")
        else:
            self.lbl_master_path.setText("Ruta: (aún no generado)")
            self.lbl_master_info.setText("Total registros: 0  |  Última actualización: —")

        # Historial
        entries = load_history()
        self.table.setRowCount(len(entries))
        for r, e in enumerate(entries):
            def cell(txt):
                item = QTableWidgetItem(str(txt))
                item.setTextAlignment(Qt.AlignCenter)
                return item
            self.table.setItem(r, 0, cell(e.get("fecha", "")))
            self.table.setItem(r, 1, cell(e.get("region", "")))
            self.table.setItem(r, 2, cell(e.get("comuna", "")))
            self.table.setItem(r, 3, cell(e.get("ciudad", "")))
            self.table.setItem(r, 4, cell(e.get("nuevos", 0)))
            self.table.setItem(r, 5, cell(e.get("actualizados", 0)))

    def _open_master(self):
        if not MASTER_EXCEL.exists():
            QMessageBox.information(self, "Archivo no encontrado",
                                    "Aún no se ha generado el archivo maestro.\n"
                                    "Ejecuta una búsqueda primero.")
            return
        _open_file(MASTER_EXCEL)

    def _open_folder(self):
        _open_file(_DATA)


# ─── Helpers OS ──────────────────────────────────────────────────────────────

def _open_file(path: Path):
    """Abre un archivo o carpeta con la aplicación predeterminada del sistema."""
    try:
        if platform.system() == "Windows":
            os.startfile(str(path))
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as e:
        print(f"No se pudo abrir: {e}")


# ─── Main Window ──────────────────────────────────────────────────────────────

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("NodoLeads · NodoConsultores")
        self.setMinimumSize(920, 700)
        self.resize(1000, 740)

        # Icono de ventana
        self._set_icon()

        # Widget central
        central = QWidget()
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # Header
        header = HeaderWidget()
        main_layout.addWidget(header)

        # Tabs
        self.tabs = QTabWidget()
        self.tabs.setContentsMargins(8, 8, 8, 8)

        self.tab_busqueda  = BusquedaTab()
        self.tab_historial = HistorialTab()

        self.tabs.addTab(self.tab_busqueda,  "  🔍  Búsqueda  ")
        self.tabs.addTab(self.tab_historial, "  📋  Historial  ")

        main_layout.addWidget(self.tabs)
        self.setCentralWidget(central)

        # Status bar
        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self.status.showMessage(
            f"NodoLeads v3.0 · NodoConsultores  —  "
            f"Archivo maestro: {MASTER_EXCEL.name}"
        )

        # Conectar señal de búsqueda completada → historial
        self.tab_busqueda.search_done.connect(self._on_search_done)

    def _set_icon(self):
        """Carga el icono desde .ico (si existe) o convierte desde jpg."""
        # Intentar crear .ico si no existe
        if not ICON_PATH.exists() and LOGO_PATH.exists():
            try:
                from PIL import Image
                TMP_DIR.mkdir(exist_ok=True)
                img = Image.open(str(LOGO_PATH))
                img.save(str(ICON_PATH), format="ICO",
                         sizes=[(16,16),(32,32),(48,48),(64,64),(128,128)])
            except Exception:
                pass

        if ICON_PATH.exists():
            self.setWindowIcon(QIcon(str(ICON_PATH)))
        elif LOGO_PATH.exists():
            self.setWindowIcon(QIcon(str(LOGO_PATH)))

    def _on_search_done(self, region: str, comuna: str, ciudad: str,
                        n_new: int, n_upd: int):
        add_history_entry(region, comuna, ciudad, n_new, n_upd)
        self.tab_historial.refresh()
        self.status.showMessage(
            f"Última búsqueda: {ciudad} — {n_new} nuevos, {n_upd} actualizados"
        )


# ─── Entry point ─────────────────────────────────────────────────────────────

def main():
    # Necesario para frozen apps que usan multiprocessing (pandas/numpy internamente)
    import multiprocessing
    multiprocessing.freeze_support()

    # Qt6 maneja HiDPI automáticamente; los atributos legacy están deprecados
    os.environ.setdefault("QT_ENABLE_HIGHDPI_SCALING", "1")

    app = QApplication(sys.argv)
    app.setApplicationName("NodoLeads")
    app.setOrganizationName("NodoConsultores")
    app.setStyleSheet(APP_QSS)

    # Fuente global
    font = QFont("Segoe UI", 10)
    app.setFont(font)

    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
