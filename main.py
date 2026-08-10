from __future__ import annotations

import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pythoncom  # type: ignore[import-untyped]
import win32com.client  # type: ignore[import-untyped]
from PySide6.QtCore import QObject, QThread, Qt, Signal
from PySide6.QtWidgets import (
	QApplication,
	QCheckBox,
	QComboBox,
	QFileDialog,
	QFormLayout,
	QGridLayout,
	QGroupBox,
	QHBoxLayout,
	QLabel,
	QLineEdit,
	QMainWindow,
	QMessageBox,
	QPushButton,
	QProgressBar,
	QTextEdit,
	QVBoxLayout,
	QWidget,
)


LAB_PROGID_CANDIDATES: dict[str, list[str]] = {
	"Photometric Lab": [
		"VirtualPhotometricLab.Application",
		"PhotometricLab.Application",
		"LabVP.Application",
		"XmpViewer.Application",
	],
	"HumanVision Lab": [
		"VirtualHumanVisionLab.Application",
		"HumanVisionLab.Application",
		"LabVHV.Application",
		"XmpViewer.Application",
	],
}

DIRECT_IMAGE_METHOD_PREFERENCES: dict[str, list[str]] = {
	"Photometric Lab": ["ExportXMPImage", "ExportXmpImage", "SaveImage"],
	"HumanVision Lab": ["ExportXMPImage", "ExportXmpImage", "SaveImage"],
}

RAG_COLORMODE_OPTIONS: list[str] = [
	"0: OptisFalseColorModeBlackToWhiteWithColor",
	"1: OptisFalseColorModeWhiteToBlackWithColor",
	"2: OptisFalseColorModeBlackToWhiteWithGray",
	"3: OptisFalseColorModeBlackToWhiteWithGray",
	"4: OptisFalseColorModeBlueToRed",
	"5: OptisFalseColorModeRedToBlue",
	"6: OptisTrueColorMode",
	"7: OptisFalseColorModeRedLevels",
	"8: OptisFalseColorModeGreenLevels",
	"9: OptisFalseColorModeBlueLevels",
	"10: OptisFalseColorModeIso",
]


def parse_rag_colormode_entry(entry: str) -> tuple[int | None, str]:
	parts = entry.split(":", 1)
	if len(parts) == 2:
		index_part = parts[0].strip()
		name_part = parts[1].strip()
		try:
			return int(index_part), name_part
		except ValueError:
			return None, entry.strip()
	return None, entry.strip()


@dataclass(slots=True)
class ExportOptions:
	lab_mode: str
	input_dir: Path
	output_dir: Path
	xml_config_file: Path | None
	filename_keyword: str
	overwrite: bool
	export_measures_txt: bool
	use_set_color_mode: bool
	colormode: str
	progid_candidates: list[str]


@dataclass(slots=True)
class FileResult:
	source: Path
	target: Path
	ok: bool
	message: str


def sanitize_candidates(raw: str) -> list[str]:
	values = [item.strip() for item in raw.split(";")]
	return [item for item in values if item]


def try_connect_com(candidates: list[str]) -> tuple[Any, str]:
	errors: list[str] = []
	for progid in candidates:
		try:
			viewer = win32com.client.Dispatch(progid)
			return viewer, progid
		except Exception as exc:  # noqa: BLE001
			errors.append(f"{progid}: {exc}")
	raise RuntimeError(
		"Unable to connect COM object. Tried: \n" + "\n".join(errors)
	)


def safe_close_viewer(viewer: Any) -> None:
	for method_name in ("Quit", "Close", "Exit"):
		method = getattr(viewer, method_name, None)
		if callable(method):
			try:
				method()
				return
			except Exception:  # noqa: BLE001
				continue


def open_xmp(viewer: Any, xmp_file: Path) -> None:
	ret = viewer.OpenFile(str(xmp_file))
	if ret not in (1, True):
		raise RuntimeError(f"OpenFile failed with return value: {ret}")


def apply_xml_template(viewer: Any, template_file: Path) -> str:
	method_names = ["ImportTemplate", "Importtemplate", "ApplyTemplate"]
	errors: list[str] = []
	for method_name in method_names:
		method = getattr(viewer, method_name, None)
		if not callable(method):
			continue

		tried_signatures = [
			(str(template_file), 1, 1, 1),
			(str(template_file), True, True, True),
		]
		for args in tried_signatures:
			try:
				result = method(*args)
			except Exception as exc:  # noqa: BLE001
				errors.append(f"{method_name}{args}: {exc}")
				continue

			if result in (None, True, 1):
				return f"{method_name}{args}"
			errors.append(f"{method_name}{args}: returned {result}")

	known = ", ".join(method_names)
	details = "\n".join(errors) if errors else "No matching template import method found"
	raise RuntimeError(
		f"XML template import failed for {template_file.name}. Tried [{known}]. Details:\n{details}"
	)


def apply_xml_config(viewer: Any, xml_file: Path, xmp_file: Path) -> str:
	method_names = [
		"LoadXML",
		"OpenXML",
		"ImportXML",
		"ApplyXML",
		"LoadSettings",
		"ImportSettings",
		"ApplyTemplate",
	]
	errors: list[str] = []
	try:
		return apply_xml_template(viewer, xml_file)
	except Exception as template_exc:  # noqa: BLE001
		errors.append(f"ImportTemplate path: {template_exc}")

	for method_name in method_names:
		method = getattr(viewer, method_name, None)
		if not callable(method):
			continue

		signatures = [
			(str(xml_file),),
			(str(xmp_file), str(xml_file)),
		]
		for args in signatures:
			try:
				result = method(*args)
			except Exception as exc:  # noqa: BLE001
				errors.append(f"{method_name}{args}: {exc}")
				continue

			if result in (None, True, 1):
				return f"{method_name}{args}"
			errors.append(f"{method_name}{args}: returned {result}")

	known = ", ".join(method_names)
	details = "\n".join(errors) if errors else "No matching XML apply method found"
	raise RuntimeError(
		f"XML config apply failed for {xmp_file.name}. Tried [ImportTemplate, {known}]. Details:\n{details}"
	)


def try_direct_image_export(viewer: Any, output_png: Path, method_names: list[str]) -> str:
	errors: list[str] = []
	for method_name in method_names:
		method = getattr(viewer, method_name, None)
		if not callable(method):
			continue

		tried_signatures = [
			(str(output_png),),
			(str(output_png), True),
			(str(output_png), 1),
		]
		for args in tried_signatures:
			try:
				result = method(*args)
			except Exception as exc:  # noqa: BLE001
				errors.append(f"{method_name}{args}: {exc}")
				continue

			if result in (None, True, 1):
				if output_png.exists() and output_png.stat().st_size > 0:
					return f"{method_name}{args}"
				errors.append(f"{method_name}{args}: returned {result}, file not created")
			else:
				errors.append(f"{method_name}{args}: returned {result}")

	known = ", ".join(method_names)
	details = "\n".join(errors) if errors else "No matching direct export method found"
	raise RuntimeError(
		f"Direct PNG export failed with methods [{known}]. Details:\n{details}"
	)


def apply_set_color_mode(viewer: Any, colormode: str) -> str:
	method_names = ["SetColorMode", "setcolormode", "SetColourMode"]
	errors: list[str] = []
	mode_index, mode_name = parse_rag_colormode_entry(colormode)

	for method_name in method_names:
		method = getattr(viewer, method_name, None)
		if not callable(method):
			continue

		arg_candidates: list[tuple[Any, ...]] = []
		if mode_index is not None:
			arg_candidates.append((mode_index,))
		arg_candidates.extend(
			[
				(mode_name,),
				(colormode,),
				(mode_name.lower(),),
				(mode_name.upper(),),
			]
		)

		for args in arg_candidates:
			try:
				result = method(*args)
			except Exception as exc:  # noqa: BLE001
				errors.append(f"{method_name}{args}: {exc}")
				continue

			if result in (None, True, 1):
				return f"{method_name}{args}"
			errors.append(f"{method_name}{args}: returned {result}")

	known = ", ".join(method_names)
	details = "\n".join(errors) if errors else "No matching SetColorMode method found"
	raise RuntimeError(
		f"SetColorMode failed for colormode={colormode}. Tried [{known}]. Details:\n{details}"
	)


def try_export_measures_txt(viewer: Any, output_txt: Path) -> str:
	method_names = ["MeasuresExportTXT", "MeasureExportTXT", "ExportMeasuresTXT"]
	errors: list[str] = []
	for method_name in method_names:
		method = getattr(viewer, method_name, None)
		if not callable(method):
			continue

		tried_signatures = [
			(str(output_txt),),
			(str(output_txt), True),
			(str(output_txt), 1),
		]
		for args in tried_signatures:
			try:
				result = method(*args)
			except Exception as exc:  # noqa: BLE001
				errors.append(f"{method_name}{args}: {exc}")
				continue

			if result in (None, True, 1):
				if output_txt.exists() and output_txt.stat().st_size > 0:
					return f"{method_name}{args}"
				errors.append(f"{method_name}{args}: returned {result}, file not created")
			else:
				errors.append(f"{method_name}{args}: returned {result}")

	known = ", ".join(method_names)
	details = "\n".join(errors) if errors else "No matching measures TXT export method found"
	raise RuntimeError(
		f"Measures TXT export failed with methods [{known}]. Details:\n{details}"
	)


def resolve_output_paths(xmp_file: Path, options: ExportOptions) -> tuple[Path, Path, bool]:
	base_stem = xmp_file.stem

	def build_paths(stem: str) -> tuple[Path, Path]:
		return (
			options.output_dir / f"{stem}.png",
			options.output_dir / f"{stem}.txt",
		)

	output_png, output_txt = build_paths(base_stem)
	if options.overwrite:
		return output_png, output_txt, False

	need_txt = options.export_measures_txt
	if not output_png.exists() and (not need_txt or not output_txt.exists()):
		return output_png, output_txt, False

	index = 1
	while True:
		stem = f"{base_stem}_{index}"
		output_png, output_txt = build_paths(stem)
		if not output_png.exists() and (not need_txt or not output_txt.exists()):
			return output_png, output_txt, True
		index += 1

def export_one_file(
	xmp_file: Path,
	options: ExportOptions,
	direct_image_methods: list[str],
) -> FileResult:
	output_png, output_txt, used_suffix = resolve_output_paths(xmp_file, options)

	viewer, progid = try_connect_com(options.progid_candidates)
	try:
		open_xmp(viewer, xmp_file)
		xml_apply_result = "disabled"
		if options.xml_config_file is not None:
			xml_apply_result = apply_xml_config(viewer, options.xml_config_file, xmp_file)

		set_color_mode_result = "disabled"
		if options.lab_mode == "Photometric Lab" and options.use_set_color_mode:
			if options.xml_config_file is None:
				set_color_mode_result = apply_set_color_mode(viewer, options.colormode)
			else:
				set_color_mode_result = "ignored_by_xml"

		direct_used = try_direct_image_export(viewer, output_png, direct_image_methods)

		measures_txt_result = "disabled"
		if options.export_measures_txt:
			measures_txt_result = try_export_measures_txt(viewer, output_txt)

		name_collision_result = "suffix_added" if used_suffix else "base_name"

		return FileResult(
			source=xmp_file,
			target=output_png,
			ok=True,
			message=(
				f"OK (COM={progid}, xml={xml_apply_result}, "
				f"setcolormode={set_color_mode_result}, direct={direct_used}, "
				f"measures_txt={measures_txt_result}, naming={name_collision_result})"
			),
		)
	except Exception as exc:  # noqa: BLE001
		return FileResult(
			source=xmp_file,
			target=output_png,
			ok=False,
			message=f"{exc}",
		)
	finally:
		safe_close_viewer(viewer)


def collect_xmp_files(input_dir: Path, filename_keyword: str = "") -> list[Path]:
	keyword = filename_keyword.strip().casefold()
	return sorted(
		path
		for path in input_dir.rglob("*")
		if path.is_file()
		and path.suffix.lower() == ".xmp"
		and (not keyword or keyword in path.name.casefold())
	)


class BatchExporterWorker(QObject):
	progress = Signal(int, int)
	log = Signal(str)
	finished = Signal(dict)

	def __init__(self, options: ExportOptions) -> None:
		super().__init__()
		self.options = options
		self._stop_event = threading.Event()

	def stop(self) -> None:
		self._stop_event.set()

	def run(self) -> None:
		pythoncom.CoInitialize()
		try:
			self._run_impl()
		finally:
			pythoncom.CoUninitialize()

	def _run_impl(self) -> None:
		files = collect_xmp_files(self.options.input_dir, self.options.filename_keyword)
		total = len(files)
		if total == 0:
			self.finished.emit(
				{
					"total": 0,
					"ok": 0,
					"failed": 0,
					"stopped": False,
					"failed_files": [],
				}
			)
			return

		direct_image_methods = DIRECT_IMAGE_METHOD_PREFERENCES.get(self.options.lab_mode, [])
		ok_count = 0
		failed_files: list[str] = []

		self.log.emit(
			f"Started with mode={self.options.lab_mode}; files={total}; input={self.options.input_dir}; "
			f"filename_keyword={self.options.filename_keyword or 'ALL'}"
		)

		for idx, xmp_file in enumerate(files, start=1):
			if self._stop_event.is_set():
				self.log.emit("Stop requested by user.")
				break

			result = export_one_file(
				xmp_file,
				self.options,
				direct_image_methods,
			)
			if result.ok:
				ok_count += 1
			else:
				failed_files.append(str(xmp_file))

			self.log.emit(f"[{idx}/{total}] {xmp_file.name}: {result.message}")
			self.progress.emit(idx, total)

		stopped = self._stop_event.is_set()
		self.finished.emit(
			{
				"total": total,
				"ok": ok_count,
				"failed": total - ok_count,
				"stopped": stopped,
				"failed_files": failed_files,
			}
		)


class MainWindow(QMainWindow):
	def __init__(self) -> None:
		super().__init__()
		self._thread: QThread | None = None
		self._worker: BatchExporterWorker | None = None
		self.setWindowTitle("Speos XMP Batch Exporter")
		self.resize(980, 680)
		self._build_ui()

	def _build_ui(self) -> None:
		root = QWidget()
		self.setCentralWidget(root)

		layout = QVBoxLayout(root)
		layout.setContentsMargins(12, 12, 12, 12)
		layout.setSpacing(10)

		config_box = QGroupBox("Batch Configuration")
		config_layout = QFormLayout(config_box)

		self.lab_combo = QComboBox()
		self.lab_combo.addItems(list(LAB_PROGID_CANDIDATES.keys()))
		self.lab_combo.currentTextChanged.connect(self._sync_progid_candidates)
		config_layout.addRow("Lab Mode", self.lab_combo)

		in_widget = QWidget()
		in_layout = QHBoxLayout(in_widget)
		in_layout.setContentsMargins(0, 0, 0, 0)
		self.input_edit = QLineEdit()
		self.input_edit.setPlaceholderText("Select input folder containing .xmp files")
		in_browse = QPushButton("Browse")
		in_browse.clicked.connect(self._choose_input_dir)
		in_layout.addWidget(self.input_edit)
		in_layout.addWidget(in_browse)
		config_layout.addRow("Input Folder", in_widget)

		out_widget = QWidget()
		out_layout = QHBoxLayout(out_widget)
		out_layout.setContentsMargins(0, 0, 0, 0)
		self.output_edit = QLineEdit()
		self.output_edit.setPlaceholderText("Select output folder for .png files")
		out_browse = QPushButton("Browse")
		out_browse.clicked.connect(self._choose_output_dir)
		out_layout.addWidget(self.output_edit)
		out_layout.addWidget(out_browse)
		config_layout.addRow("Output Folder", out_widget)

		xml_widget = QWidget()
		xml_layout = QHBoxLayout(xml_widget)
		xml_layout.setContentsMargins(0, 0, 0, 0)
		self.xml_edit = QLineEdit()
		self.xml_edit.setPlaceholderText("Optional XML template file (.xml)")
		xml_browse = QPushButton("Browse")
		xml_browse.clicked.connect(self._choose_xml_file)
		xml_layout.addWidget(self.xml_edit)
		xml_layout.addWidget(xml_browse)
		config_layout.addRow("XML Template", xml_widget)

		self.filename_keyword_edit = QLineEdit()
		self.filename_keyword_edit.setPlaceholderText("Optional keyword filter in filename (case-insensitive)")
		config_layout.addRow("Filename Keyword", self.filename_keyword_edit)

		self.progid_edit = QLineEdit()
		self.progid_edit.setToolTip("Semicolon separated ProgID list")
		config_layout.addRow("ProgID Candidates", self.progid_edit)

		option_grid = QWidget()
		grid = QGridLayout(option_grid)
		grid.setContentsMargins(0, 0, 0, 0)

		self.overwrite_check = QCheckBox("Overwrite existing outputs (PNG/TXT)")
		self.measures_txt_check = QCheckBox("Export measures TXT (MeasuresExportTXT)")
		self.set_color_mode_check = QCheckBox("Use SetColorMode (Photometric only)")
		self.set_color_mode_check.setChecked(True)

		self.colormode_combo = QComboBox()
		self.colormode_combo.addItems(RAG_COLORMODE_OPTIONS)
		default_mode = RAG_COLORMODE_OPTIONS[0]
		for mode in RAG_COLORMODE_OPTIONS:
			if "inferno" in mode.lower():
				default_mode = mode
				break
		self.colormode_combo.setCurrentText(default_mode)

		grid.addWidget(self.overwrite_check, 0, 0)
		grid.addWidget(self.measures_txt_check, 0, 1)
		grid.addWidget(self.set_color_mode_check, 1, 0)
		grid.addWidget(QLabel("Colormode"), 2, 0)
		grid.addWidget(self.colormode_combo, 2, 1)
		config_layout.addRow("Image Options", option_grid)

		buttons = QWidget()
		button_layout = QHBoxLayout(buttons)
		button_layout.setContentsMargins(0, 0, 0, 0)

		self.check_button = QPushButton("Check COM")
		self.check_button.clicked.connect(self._check_com)
		self.start_button = QPushButton("Start")
		self.start_button.clicked.connect(self._start_batch)
		self.stop_button = QPushButton("Stop")
		self.stop_button.setEnabled(False)
		self.stop_button.clicked.connect(self._stop_batch)

		button_layout.addWidget(self.check_button)
		button_layout.addStretch(1)
		button_layout.addWidget(self.start_button)
		button_layout.addWidget(self.stop_button)
		config_layout.addRow(buttons)

		layout.addWidget(config_box)

		self.progress = QProgressBar()
		self.progress.setAlignment(Qt.AlignmentFlag.AlignCenter)
		layout.addWidget(self.progress)

		self.status_label = QLabel("Idle")
		layout.addWidget(self.status_label)

		self.log_box = QTextEdit()
		self.log_box.setReadOnly(True)
		layout.addWidget(self.log_box, stretch=1)

		self._sync_progid_candidates(self.lab_combo.currentText())
		self.xml_edit.textChanged.connect(self._sync_colormode_state)
		self.lab_combo.currentTextChanged.connect(self._sync_colormode_state)
		self._sync_colormode_state(self.xml_edit.text())

	def _choose_input_dir(self) -> None:
		folder = QFileDialog.getExistingDirectory(self, "Select input directory")
		if folder:
			self.input_edit.setText(folder)

	def _choose_output_dir(self) -> None:
		folder = QFileDialog.getExistingDirectory(self, "Select output directory")
		if folder:
			self.output_edit.setText(folder)

	def _choose_xml_file(self) -> None:
		file_path, _ = QFileDialog.getOpenFileName(
			self,
			"Select XML template file",
			"",
			"XML Files (*.xml);;All Files (*)",
		)
		if file_path:
			self.xml_edit.setText(file_path)

	def _sync_colormode_state(self, xml_path: str) -> None:
		has_xml = bool(xml_path.strip())
		is_photometric = self.lab_combo.currentText() == "Photometric Lab"
		self.colormode_combo.setEnabled(not has_xml)
		if has_xml:
			self.colormode_combo.setToolTip("Ignored when XML template is provided")
		else:
			self.colormode_combo.setToolTip("")

		# SetColorMode is available only for Photometric Lab and only when XML is not used.
		allow_set_color = is_photometric and not has_xml
		self.set_color_mode_check.setEnabled(allow_set_color)
		if allow_set_color:
			self.set_color_mode_check.setToolTip("")
		else:
			if not is_photometric:
				self.set_color_mode_check.setToolTip("Available only in Photometric Lab")
			else:
				self.set_color_mode_check.setToolTip("Ignored when XML template is provided")

	def _sync_progid_candidates(self, mode: str) -> None:
		values = LAB_PROGID_CANDIDATES.get(mode, [])
		self.progid_edit.setText("; ".join(values))

	def _append_log(self, message: str) -> None:
		self.log_box.append(message)

	def _build_options(self) -> ExportOptions:
		input_dir = Path(self.input_edit.text().strip())
		output_dir = Path(self.output_edit.text().strip())
		xml_raw = self.xml_edit.text().strip()
		xml_file = Path(xml_raw) if xml_raw else None
		if not input_dir.exists() or not input_dir.is_dir():
			raise ValueError("Input folder does not exist.")
		if not output_dir.exists():
			output_dir.mkdir(parents=True, exist_ok=True)
		if not output_dir.is_dir():
			raise ValueError("Output folder is not a directory.")
		if xml_file is not None:
			if not xml_file.exists() or not xml_file.is_file():
				raise ValueError("XML template file does not exist.")
			if xml_file.suffix.lower() != ".xml":
				raise ValueError("XML template must be a .xml file.")

		candidates = sanitize_candidates(self.progid_edit.text().strip())
		if not candidates:
			raise ValueError("ProgID candidates cannot be empty.")

		return ExportOptions(
			lab_mode=self.lab_combo.currentText(),
			input_dir=input_dir,
			output_dir=output_dir,
			xml_config_file=xml_file,
			filename_keyword=self.filename_keyword_edit.text().strip(),
			overwrite=self.overwrite_check.isChecked(),
			export_measures_txt=self.measures_txt_check.isChecked(),
			use_set_color_mode=self.set_color_mode_check.isChecked(),
			colormode=self.colormode_combo.currentText().strip() or "inferno",
			progid_candidates=candidates,
		)

	def _check_com(self) -> None:
		raw = self.progid_edit.text().strip()
		candidates = sanitize_candidates(raw)
		if not candidates:
			QMessageBox.warning(self, "Validation", "ProgID candidates cannot be empty.")
			return

		try:
			pythoncom.CoInitialize()
			viewer, progid = try_connect_com(candidates)
			safe_close_viewer(viewer)
			QMessageBox.information(self, "COM Check", f"Connected successfully: {progid}")
		except Exception as exc:  # noqa: BLE001
			QMessageBox.critical(self, "COM Check Failed", str(exc))
		finally:
			pythoncom.CoUninitialize()

	def _start_batch(self) -> None:
		if self._thread is not None:
			QMessageBox.warning(self, "Running", "A batch task is already running.")
			return

		try:
			options = self._build_options()
		except Exception as exc:  # noqa: BLE001
			QMessageBox.warning(self, "Validation", str(exc))
			return

		self.log_box.clear()
		self.progress.setValue(0)
		self.status_label.setText("Running...")
		self.start_button.setEnabled(False)
		self.check_button.setEnabled(False)
		self.stop_button.setEnabled(True)

		self._thread = QThread(self)
		self._worker = BatchExporterWorker(options)
		self._worker.moveToThread(self._thread)

		self._thread.started.connect(self._worker.run)
		self._worker.progress.connect(self._on_progress)
		self._worker.log.connect(self._append_log)
		self._worker.finished.connect(self._on_finished)
		self._worker.finished.connect(self._thread.quit)
		self._thread.finished.connect(self._cleanup_worker)

		self._thread.start()

	def _stop_batch(self) -> None:
		if self._worker is not None:
			self._worker.stop()
			self.status_label.setText("Stopping...")
			self.stop_button.setEnabled(False)

	def _on_progress(self, current: int, total: int) -> None:
		if total <= 0:
			self.progress.setValue(0)
			return
		percent = int(current * 100 / total)
		self.progress.setValue(percent)
		self.status_label.setText(f"Running: {current}/{total}")

	def _on_finished(self, summary: dict) -> None:
		total = summary.get("total", 0)
		ok = summary.get("ok", 0)
		failed = summary.get("failed", 0)
		stopped = summary.get("stopped", False)

		self.progress.setValue(100 if total > 0 else 0)
		if stopped:
			self.status_label.setText(f"Stopped: {ok}/{total} done")
		else:
			self.status_label.setText(f"Done: {ok} success, {failed} failed")

		self._append_log("-")
		self._append_log(f"Summary: total={total}, success={ok}, failed={failed}")
		failed_files = summary.get("failed_files", [])
		if failed_files:
			self._append_log("Failed files:")
			for item in failed_files:
				self._append_log(f"  {item}")

	def _cleanup_worker(self) -> None:
		self.start_button.setEnabled(True)
		self.check_button.setEnabled(True)
		self.stop_button.setEnabled(False)

		if self._worker is not None:
			self._worker.deleteLater()
			self._worker = None

		if self._thread is not None:
			self._thread.deleteLater()
			self._thread = None


def run_app() -> int:
	app = QApplication([])
	window = MainWindow()
	window.show()
	return app.exec()


if __name__ == "__main__":
	try:
		raise SystemExit(run_app())
	except Exception:  # noqa: BLE001
		print("Unexpected fatal error:")
		print(traceback.format_exc())
		raise
