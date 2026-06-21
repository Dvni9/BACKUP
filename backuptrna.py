"""
Requisitos:
    pip install PyQt5 python-docx google-cloud-speech google-cloud-storage
    Coloca tu archivo de credenciales en: `claves.json` (junto a este script).
"""

import sys
import os
import time
import threading
from pathlib import Path
from datetime import datetime

# ── GUI ────────────────────────────────────────────────────────────────────────
from PyQt5.QtWidgets import (
    QApplication, QWidget, QVBoxLayout,
    QPushButton, QLabel, QFileDialog, QMessageBox,
    QProgressBar, QGroupBox, QTextEdit
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal
from PyQt5.QtGui import QFont

# ── Word ───────────────────────────────────────────────────────────────────────
from docx import Document
from docx.shared import Pt

# ── Google Cloud (Vertex AI + GCS) ───────────────────────────────────────────
from google.cloud import storage
from google.cloud.speech_v2 import SpeechClient
from google.cloud.speech_v2.types import cloud_speech


# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURACIÓN
# ══════════════════════════════════════════════════════════════════════════════

PROJECT_ID = "gen-lang-client-0998718066"
BUCKET_NAME = " transcripcion-audios-empresa".strip()
LOCATION = "global"

# Prefijo en GCS donde se subirá temporalmente el audio.
GCS_UPLOAD_PREFIX = "transcripcion/"
SPEECH_MODEL = "long"
MIN_SPEAKERS = 2
MAX_SPEAKERS = 8
POLL_SECONDS = 15

# Autenticación: Vertex + GCS usan credenciales desde GOOGLE_APPLICATION_CREDENTIALS.
BASE_DIR = Path(os.path.dirname(sys.executable))
CREDENTIALS_PATH = BASE_DIR / "claves.json"
os.environ.setdefault("GOOGLE_APPLICATION_CREDENTIALS", str(CREDENTIALS_PATH))
if not CREDENTIALS_PATH.exists():
    raise FileNotFoundError(
        f"No se encontró `claves.json` en: {CREDENTIALS_PATH}. "
        f"Crea el archivo con tus credenciales de Google Cloud (Service Account)."
    )

MIME_TYPES = {
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".m4a": "audio/mp4",
    ".aac": "audio/aac",
    ".flac": "audio/flac",
    ".ogg": "audio/ogg",
}



def format_hhmmss(total_seconds: float) -> str:
    secs = max(0, int(total_seconds))
    h = secs // 3600
    m = (secs % 3600) // 60
    s = secs % 60
    return f"{h:02d}:{m:02d}:{s:02d}"


def duration_to_seconds(duration_obj) -> float:
    if duration_obj is None:
        return 0.0
    seconds = float(getattr(duration_obj, "seconds", 0) or 0)
    nanos = float(getattr(duration_obj, "nanos", 0) or 0)
    return seconds + (nanos / 1_000_000_000.0)


def build_transcript_from_words(results) -> str:
    speaker_map = {}
    speaker_idx = 1
    turns = []
    current_speaker = None
    current_start = 0.0
    current_words = []

    for result in results:
        alternatives = getattr(result, "alternatives", None) or []
        if not alternatives:
            continue
        words = getattr(alternatives[0], "words", None) or []
        for word_info in words:
            raw_speaker = getattr(word_info, "speaker_label", None) or "unknown"
            if raw_speaker not in speaker_map:
                speaker_map[raw_speaker] = speaker_idx
                speaker_idx += 1
            speaker_num = speaker_map[raw_speaker]

            start_obj = getattr(word_info, "start_offset", None) or getattr(word_info, "start_time", None)
            start_sec = duration_to_seconds(start_obj)
            token = getattr(word_info, "word", "") or ""

            if current_speaker != speaker_num:
                if current_words:
                    turns.append((current_speaker, current_start, " ".join(current_words).strip()))
                current_speaker = speaker_num
                current_start = start_sec
                current_words = [token]
            else:
                current_words.append(token)

    if current_words:
        turns.append((current_speaker, current_start, " ".join(current_words).strip()))

    output_lines = []
    for speaker_num, start_sec, text in turns:
        if text:
            output_lines.append(f"[Participante {speaker_num}] {format_hhmmss(start_sec)}: {text}")
    return "\n".join(output_lines).strip()


def guardar_word(texto: str, ruta_salida: Path, nombre_audio: str) -> None:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)
    style.font.bold = False

    # Documento uniforme: Arial 11 negro, sin negritas/colores/tamaños especiales.
    doc.add_paragraph(f"Archivo: {nombre_audio}")
    doc.add_paragraph(f"Fecha de transcripción: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    doc.add_paragraph("")

    for linea in texto.splitlines():
        linea = linea.strip()
        if not linea:
            doc.add_paragraph()
            continue
        doc.add_paragraph(linea)

    doc.save(str(ruta_salida))


# ══════════════════════════════════════════════════════════════════════════════
# HILO DE TRANSCRIPCIÓN
# ══════════════════════════════════════════════════════════════════════════════
class WorkerThread(QThread):
    progreso      = pyqtSignal(str)
    progreso_tick = pyqtSignal(str)
    terminado     = pyqtSignal(str)
    error         = pyqtSignal(str)

    def __init__(self, audio_path: str):
        super().__init__()
        self.audio_path = audio_path
        self._tick_stop = threading.Event()

    def _iniciar_contador(self, label: str):
        self._tick_stop.clear()
        inicio = time.time()
        def tick():
            while not self._tick_stop.is_set():
                s = int(time.time() - inicio)
                m, s = divmod(s, 60)
                self.progreso_tick.emit(f" {label} {m:02d}:{s:02d}")
                time.sleep(1)
        threading.Thread(target=tick, daemon=True).start()

    def _detener_contador(self):
        self._tick_stop.set()

    def run(self):
        ruta = Path(self.audio_path)
        blob = None
        blob_deleted = False

        try:
            if not ruta.exists():
                raise FileNotFoundError(f"No existe el archivo de audio: {ruta}")

            storage_client = storage.Client()
            bucket = storage_client.bucket(BUCKET_NAME)

            # Subir al bucket para que Vertex AI pueda referenciarlo por URI.
            timestamp = int(time.time())
            blob_name = f"{GCS_UPLOAD_PREFIX}{timestamp}_{ruta.name}"
            blob = bucket.blob(blob_name)

            self.progreso.emit("Subiendo archivo...")
            self._iniciar_contador("Subiendo archivo...")
            blob.upload_from_filename(str(ruta))
            self._detener_contador()

            gcs_uri = f"gs://{BUCKET_NAME}/{blob_name}"

            self.progreso.emit("Transcribiendo...")
            self._iniciar_contador("Transcribiendo...")
            client = SpeechClient()
            recognizer = f"projects/{PROJECT_ID}/locations/{LOCATION}/recognizers/_"
            mime_type = MIME_TYPES.get(ruta.suffix.lower(), "audio/mpeg")

            config = cloud_speech.RecognitionConfig(
                # Sin encoding/sample rate hardcodeados: Speech-to-Text v2 autodetecta.
                auto_decoding_config=cloud_speech.AutoDetectDecodingConfig(),
                language_codes=["es-ES"],
                model=SPEECH_MODEL,
                features=cloud_speech.RecognitionFeatures(
                    enable_word_time_offsets=True,
                    # Desactivado temporalmente para pruebas con modelos sin diarización.
                    # diarization_config=cloud_speech.SpeakerDiarizationConfig(
                    #     min_speaker_count=MIN_SPEAKERS,
                    #     max_speaker_count=MAX_SPEAKERS,
                    # ),
                ),
            )

            request = cloud_speech.BatchRecognizeRequest(
                recognizer=recognizer,
                config=config,
                files=[cloud_speech.BatchRecognizeFileMetadata(uri=gcs_uri)],
                recognition_output_config=cloud_speech.RecognitionOutputConfig(
                    inline_response_config=cloud_speech.InlineOutputConfig()
                ),
            )

            operation = client.batch_recognize(request=request)
            self.progreso.emit("Operación LRO iniciada en Speech-to-Text v2.")

            while not operation.done():
                self.progreso.emit("Procesando en Speech-to-Text... (esperando 15s)")
                time.sleep(POLL_SECONDS)

            response = operation.result()
            # Log de respuesta cruda para diagnóstico de resultados vacíos.
            raw_preview = str(response)
            if len(raw_preview) > 4000:
                raw_preview = raw_preview[:4000] + "... [truncado]"
            self.progreso.emit("Respuesta cruda STT (preview):")
            self.progreso.emit(raw_preview)

            self._detener_contador()
            all_results = []
            for _, file_result in (getattr(response, "results", None) or {}).items():
                inline_result = getattr(file_result, "inline_result", None)
                transcript = getattr(inline_result, "transcript", None)
                result_list = getattr(transcript, "results", None) or []
                if not result_list:
                    legacy_transcript = getattr(file_result, "transcript", None)
                    result_list = getattr(legacy_transcript, "results", None) or []
                all_results.extend(result_list)

            texto = build_transcript_from_words(all_results)
            if not texto:
                raise RuntimeError("La API respondió sin texto. Comprueba el archivo de audio.")

            self.progreso.emit("Limpiando almacenamiento...")
            try:
                blob.delete()
                blob_deleted = True
            except Exception:
                # La transcripción ya está hecha; si falla el borrado, informaremos con el error al final.
                pass

            self.progreso.emit(" Generando documento Word...")
            salida = ruta.parent / (ruta.stem + "_transcripcion.docx")
            guardar_word(texto, salida, ruta.name)
            self.terminado.emit(str(salida))

        except Exception as e:
            self._detener_contador()
            self.error.emit(str(e))
        finally:
            self._detener_contador()
            if blob is not None and not blob_deleted:
                try:
                    blob.delete()
                except Exception:
                    pass


# ══════════════════════════════════════════════════════════════════════════════
# INTERFAZ GRÁFICA
# ══════════════════════════════════════════════════════════════════════════════
class TranscriptorApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Transcriptor de Sesiones · Vertex AI")
        from PyQt5.QtGui import QIcon
        self.setWindowIcon(QIcon("icono.ico"))
        self.setMinimumWidth(520)
        self.audio_path = None
        self.worker     = None
        self._build_ui()

    def _build_ui(self):
        root = QVBoxLayout()
        root.setSpacing(12)
        root.setContentsMargins(20, 20, 20, 20)
        self.setLayout(root)

        grp_cfg = QGroupBox("Configuración Vertex AI")
        lay_cfg = QVBoxLayout()
        lay_cfg.addWidget(QLabel(f"Proyecto: {PROJECT_ID}"))
        lay_cfg.addWidget(QLabel(f"Bucket: {BUCKET_NAME}"))
        lay_cfg.addWidget(QLabel(f"Región: {LOCATION}"))
        lay_cfg.addWidget(QLabel(f"Credenciales: {CREDENTIALS_PATH.name}"))
        grp_cfg.setLayout(lay_cfg)
        root.addWidget(grp_cfg)

        grp_file = QGroupBox("Archivo de audio")
        lay_file = QVBoxLayout()
        btn_file = QPushButton("  Seleccionar archivo de audio…")
        btn_file.clicked.connect(self._elegir_archivo)
        self.lbl_file = QLabel("Ningún archivo seleccionado")
        self.lbl_file.setStyleSheet("color: gray; font-size: 10px;")
        lay_file.addWidget(btn_file)
        lay_file.addWidget(self.lbl_file)
        grp_file.setLayout(lay_file)
        root.addWidget(grp_file)

        self.btn_go = QPushButton("▶Generar transcripción")
        self.btn_go.setEnabled(False)
        self.btn_go.setFixedHeight(40)
        self.btn_go.setFont(QFont("Arial", 11, QFont.Bold))
        self.btn_go.clicked.connect(self._transcribir)
        root.addWidget(self.btn_go)

        self.progress = QProgressBar()
        self.progress.setRange(0, 0)
        self.progress.setVisible(False)
        root.addWidget(self.progress)

        self.log = QTextEdit()
        self.log.setReadOnly(True)
        self.log.setFixedHeight(110)
        self.log.setFont(QFont("Courier New", 9))
        root.addWidget(self.log)

    def _elegir_archivo(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Selecciona audio", "",
            "Audio (*.mp3 *.wav *.m4a *.aac *.flac *.ogg)"
        )
        if path:
            self.audio_path = path
            self.lbl_file.setText(Path(path).name)
            self.lbl_file.setStyleSheet("color: black; font-size: 10px;")
            self.btn_go.setEnabled(True)

    def _log(self, msg: str):
        self.log.append(msg)

    def _log_tick(self, msg: str):
        cursor = self.log.textCursor()
        cursor.movePosition(cursor.End)
        cursor.select(cursor.LineUnderCursor)
        cursor.removeSelectedText()
        cursor.deletePreviousChar()
        self.log.setTextCursor(cursor)
        self.log.append(msg)

    def _transcribir(self):
        self.btn_go.setEnabled(False)
        self.progress.setVisible(True)
        self.log.clear()

        self.worker = WorkerThread(self.audio_path)
        self.worker.progreso.connect(self._log)
        self.worker.progreso_tick.connect(self._log_tick)
        self.worker.terminado.connect(self._on_ok)
        self.worker.error.connect(self._on_error)
        self.worker.start()

    def _on_ok(self, ruta: str):
        self.progress.setVisible(False)
        self.btn_go.setEnabled(True)
        self._log(f" Documento guardado en:\n   {ruta}")
        QMessageBox.information(self, "Transcripción completada",
                                f"Archivo guardado en:\n{ruta}")

    def _on_error(self, msg: str):
        self.progress.setVisible(False)
        self.btn_go.setEnabled(True)
        self._log(f"Error: {msg}")
        QMessageBox.critical(self, "Error en la transcripción", msg)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = TranscriptorApp()
    window.show()
    sys.exit(app.exec_())