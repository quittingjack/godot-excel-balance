@tool
extends VBoxContainer
## Excel Balance Editor dock: threaded XLSX read/export, debounced save watcher,
## 3-way conflict checking, and native Godot Editor Undo/Redo.

const Model := preload("res://addons/excel_balance/balance_model.gd")
const BalanceIO := preload("res://addons/excel_balance/balance_io.gd")
const BalanceSchema := preload("res://addons/excel_balance/balance_schema.gd")

const PYTHON_SCRIPT := "res://addons/excel_balance/python/workbook.py"
const POLL_INTERVAL_SEC := 0.5
const STABLE_DEBOUNCE_SEC := 1.0

var undo_redo: EditorUndoRedoManager
var _thread: Thread
var _busy := false
var _poll := 0.0
var _observed_hash := ""
var _pending_hash := ""
var _stable_elapsed := 0.0
var _job := ""
var _job_directory := ""
var _job_book := ""
var _job_hash := ""
var _job_schema := ""
var _picker_action := "open_workbook"


func _ready() -> void:
	%Apply.pressed.connect(func(): start_read("apply"))
	%Check.pressed.connect(func(): start_read("check"))
	%Open.pressed.connect(_open_workbook)
	%Browse.pressed.connect(func(): _choose("open_workbook"))
	%BrowseSchema.pressed.connect(func(): _choose("open_schema"))
	%Export.pressed.connect(func(): _choose("export_workbook"))
	%FilePicker.file_selected.connect(_picked)
	%Workbook.text_submitted.connect(func(_text): _reset_watch())
	%Workbook.focus_exited.connect(_reset_watch)
	%Schema.text_submitted.connect(func(_text): _save_preferences())
	%Schema.focus_exited.connect(_save_preferences)
	%Python.focus_exited.connect(_save_preferences)
	%Watch.toggled.connect(func(_value): _reset_watch())

	var default_book := BalanceSchema.resolve_default_workbook()
	var default_schema := BalanceSchema.resolve_schema_path()
	if Engine.is_editor_hint():
		var settings := EditorInterface.get_editor_settings()
		%Workbook.text = str(settings.get_project_metadata("excel_balance", "workbook", default_book))
		%Schema.text = str(settings.get_project_metadata("excel_balance", "schema", default_schema))
		%Python.text = str(settings.get_project_metadata("excel_balance", "python", ""))
		%Watch.button_pressed = bool(settings.get_project_metadata("excel_balance", "watch", false))
	else:
		%Workbook.text = default_book
		%Schema.text = default_schema
	_reset_watch()
	set_process(Engine.is_editor_hint() and DisplayServer.get_name() != "headless")


func _book_path() -> String:
	var raw: String = %Workbook.text.strip_edges()
	return ProjectSettings.globalize_path(raw) if raw.begins_with("res://") or raw.begins_with("user://") else raw


func _schema_path() -> String:
	return BalanceSchema.resolve_schema_path(%Schema.text.strip_edges())


func _open_workbook() -> void:
	var path := _book_path()
	if path.is_empty() or not FileAccess.file_exists(path):
		%Result.text = "Workbook not found: %s\nClick 'Export Fresh Workbook...' to generate one." % path
		return
	OS.shell_open(path)


func _save_preferences() -> void:
	if not Engine.is_editor_hint():
		return
	var settings := EditorInterface.get_editor_settings()
	settings.set_project_metadata("excel_balance", "workbook", %Workbook.text)
	settings.set_project_metadata("excel_balance", "schema", %Schema.text)
	settings.set_project_metadata("excel_balance", "python", %Python.text)
	settings.set_project_metadata("excel_balance", "watch", %Watch.button_pressed)


func _reset_watch() -> void:
	_save_preferences()
	var path := _book_path()
	_observed_hash = FileAccess.get_sha256(path) if (not path.is_empty() and FileAccess.file_exists(path)) else ""
	_pending_hash = ""
	_stable_elapsed = 0.0


func _process(delta: float) -> void:
	if _busy or not %Watch.button_pressed:
		return
	if Engine.is_editor_hint() and EditorInterface.get_resource_filesystem().is_scanning():
		return
	_poll += delta
	if _poll < POLL_INTERVAL_SEC:
		return
	var elapsed := _poll
	_poll = 0.0
	var path := _book_path()
	if path.is_empty() or not FileAccess.file_exists(path):
		return
	var fingerprint := FileAccess.get_sha256(path)
	if fingerprint == "" or fingerprint == _observed_hash:
		_pending_hash = ""
		return
	if fingerprint != _pending_hash:
		_pending_hash = fingerprint
		_stable_elapsed = 0.0
		return
	_stable_elapsed += elapsed
	if _stable_elapsed >= STABLE_DEBOUNCE_SEC:
		_observed_hash = fingerprint
		start_read("apply")


func _choose(action: String) -> void:
	_picker_action = action
	if action == "open_schema":
		%FilePicker.file_mode = FileDialog.FILE_MODE_OPEN_FILE
		%FilePicker.filters = PackedStringArray(["*.json ; Balance Schema JSON"])
		var current_schema := ProjectSettings.globalize_path(_schema_path())
		%FilePicker.current_dir = current_schema.get_base_dir()
		%FilePicker.current_file = current_schema.get_file()
	elif action == "export_workbook":
		%FilePicker.file_mode = FileDialog.FILE_MODE_SAVE_FILE
		%FilePicker.filters = PackedStringArray(["*.xlsx ; Excel Workbook"])
		%FilePicker.current_dir = _book_path().get_base_dir()
		%FilePicker.current_file = "balance_workbook_fresh.xlsx"
	else:
		%FilePicker.file_mode = FileDialog.FILE_MODE_OPEN_FILE
		%FilePicker.filters = PackedStringArray(["*.xlsx ; Excel Workbook"])
		%FilePicker.current_dir = _book_path().get_base_dir()
		%FilePicker.current_file = _book_path().get_file()
	%FilePicker.popup_centered_ratio(0.65)


func _picked(path: String) -> void:
	var localized := ProjectSettings.localize_path(path)
	var display_path := localized if localized.begins_with("res://") else path
	if _picker_action == "export_workbook":
		start_export(path)
	elif _picker_action == "open_schema":
		%Schema.text = display_path
		_save_preferences()
	else:
		%Workbook.text = display_path
		_reset_watch()


func _python_executable() -> String:
	var explicit: String = %Python.text.strip_edges()
	if not explicit.is_empty():
		return explicit
	var env_python := OS.get_environment("EXCEL_BALANCE_PYTHON").strip_edges()
	if not env_python.is_empty():
		return env_python
	return "python" if OS.has_feature("windows") else "python3"


func start_read(action: String) -> void:
	if _busy:
		return
	var book := _book_path()
	if book.is_empty() or not FileAccess.file_exists(book):
		%Result.text = "Workbook not found: %s" % book
		return
	_begin(action)
	var arguments := PackedStringArray([
		ProjectSettings.globalize_path(PYTHON_SCRIPT),
		"read",
		"--input", _job_book,
		"--out", _job_directory.path_join("payload.json"),
	])
	_run_python(arguments)


func start_export(destination: String) -> void:
	if _busy:
		return
	var schema_path := _schema_path()
	var model := Model.new()
	model.load_catalog(schema_path)
	var doc := model.document()
	if not model.errors.is_empty():
		%Result.text = "Export blocked due to schema/resource errors:\n" + "\n".join(model.errors)
		return
	_begin("export")
	_job_book = destination
	var input_path := _job_directory.path_join("document.json")
	if BalanceIO.write_json(input_path, doc) != OK:
		_finish_error("Failed to create temporary export JSON file.")
		return
	# Save FileDialog already confirms replacing an existing destination.
	_run_python(PackedStringArray([
		ProjectSettings.globalize_path(PYTHON_SCRIPT),
		"build",
		"--input", input_path,
		"--out", destination,
		"--overwrite",
	]))


func _begin(action: String) -> void:
	_job = action
	_job_book = _book_path()
	_job_schema = _schema_path()
	_job_hash = FileAccess.get_sha256(_job_book) if (not _job_book.is_empty() and FileAccess.file_exists(_job_book)) else ""
	_job_directory = ProjectSettings.globalize_path("res://.godot/excel_balance/jobs/%d" % Time.get_ticks_usec())
	DirAccess.make_dir_recursive_absolute(_job_directory)
	_set_busy(true)
	%Result.text = "Processing workbook..."


func _run_python(arguments: PackedStringArray) -> void:
	arguments.append_array(["--status", _job_directory.path_join("status.json")])
	_thread = Thread.new()
	var error := _thread.start(_python_worker.bind(_python_executable(), arguments))
	if error != OK:
		_thread = null
		_finish_error("Could not start background worker thread: %s" % error_string(error))


func _python_worker(executable: String, arguments: PackedStringArray) -> void:
	var output: Array = []
	var code := OS.execute(executable, arguments, output, true, false)
	_python_finished.call_deferred(code, "\n".join(output))


func _python_finished(code: int, output: String) -> void:
	if _thread != null:
		_thread.wait_to_finish()
		_thread = null
	if code != 0:
		var status_path := _job_directory.path_join("status.json")
		var message := str(BalanceIO.read_json(status_path).get("error", output)) if FileAccess.file_exists(status_path) else output
		if message.strip_edges().is_empty():
			message = "Python exited with code %d. Verify Python 3.10+ is installed or set the Python path above." % code
		_finish_error("Excel processing failed:\n" + message)
		return

	if _job == "export":
		var localized := ProjectSettings.localize_path(_job_book)
		%Workbook.text = localized if localized.begins_with("res://") else _job_book
		_reset_watch()
		%Result.text = "Exported fresh workbook: %s\nClick 'Open Workbook' to edit yellow columns in Excel or LibreOffice." % _job_book
		_set_busy(false)
		return

	if FileAccess.get_sha256(_job_book) != _job_hash:
		_finish_error("The workbook changed on disk while reading. Nothing was applied; click Apply again or wait for the next watch cycle.")
		return

	var payload := BalanceIO.read_json(_job_directory.path_join("payload.json"))
	var model := Model.new()
	model.load_catalog(_job_schema)
	var workbook_id := str(payload.get("workbook_id", ""))
	var before_state := BalanceIO.load_history(workbook_id)
	var result := model.plan(payload, before_state)
	if not result.errors.is_empty():
		_finish_error("Validation failed (no files modified):\n" + "\n".join(result.errors))
		return

	if _job == "check":
		%Result.text = _summary(result.steps, "Validation passed (dry run — no files written)")
		_set_busy(false)
		return

	var problems := model.apply_steps(result.steps)
	if not problems.is_empty():
		_finish_error("Apply aborted (no files modified):\n" + "\n".join(problems))
		return

	if BalanceIO.write_json(BalanceIO.history_path(workbook_id), result.history) != OK:
		_finish_error("Resources were saved, but updating workbook history failed. Export a fresh workbook before making further edits.")
		return

	if not result.steps.is_empty() and undo_redo != null:
		undo_redo.create_action("Apply Excel Balance", UndoRedo.MERGE_DISABLE, self)
		undo_redo.add_do_method(self, "_history_apply", result.steps, true, workbook_id, result.history, _job_schema)
		undo_redo.add_undo_method(self, "_history_apply", result.steps, false, workbook_id, before_state, _job_schema)
		undo_redo.commit_action(false)

	_observed_hash = _job_hash
	if Engine.is_editor_hint():
		EditorInterface.get_resource_filesystem().scan()
	%Result.text = _summary(result.steps, "Applied successfully")
	_set_busy(false)


func _history_apply(steps: Array, forward: bool, workbook_id: String, state: Dictionary, schema_path: String) -> void:
	var model := Model.new()
	model.load_catalog(schema_path)
	var problems := model.apply_steps(steps, forward)
	if problems.is_empty():
		BalanceIO.write_json(BalanceIO.history_path(workbook_id), state)
		if Engine.is_editor_hint():
			EditorInterface.get_resource_filesystem().scan()
		%Result.text = _summary(steps, "Redo applied" if forward else "Undo completed (resources restored)")
	else:
		%Result.text = "Undo/Redo aborted:\n" + "\n".join(problems)


func _summary(steps: Array, caption: String) -> String:
	var text := "%s: %d field change(s).\n" % [caption, steps.size()]
	if steps.is_empty():
		text += "All spreadsheet cells match current .tres resources."
		return text
	for step in steps:
		text += "  - %s/%s.%s: %s -> %s\n" % [
			step.sheet,
			step.id,
			step.field,
			JSON.stringify(step.before),
			JSON.stringify(step.after),
		]
	return text


func _finish_error(message: String) -> void:
	%Result.text = message
	_set_busy(false)


func _set_busy(value: bool) -> void:
	_busy = value
	for button in [%Apply, %Check, %Export, %Browse, %BrowseSchema]:
		button.disabled = value
	%Workbook.editable = not value
	%Schema.editable = not value
	%Python.editable = not value


func _exit_tree() -> void:
	if _thread != null:
		_thread.wait_to_finish()
		_thread = null
