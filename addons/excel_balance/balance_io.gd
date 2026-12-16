@tool
extends RefCounted
## Shared JSON I/O and per-workbook applied-baseline history storage for Excel Balance.

const DEFAULT_HISTORY_DIR := "res://.godot/excel_balance/history"


static func write_json(path: String, data: Dictionary) -> Error:
	var global_path := ProjectSettings.globalize_path(path) if path.begins_with("res://") or path.begins_with("user://") else path
	var mk_err := DirAccess.make_dir_recursive_absolute(global_path.get_base_dir())
	if mk_err != OK and mk_err != ERR_ALREADY_EXISTS:
		return mk_err
	var file := FileAccess.open(global_path, FileAccess.WRITE)
	if file == null:
		return FileAccess.get_open_error()
	file.store_string(JSON.stringify(data, "\t"))
	file.flush()
	return file.get_error()


static func read_json(path: String) -> Dictionary:
	var global_path := ProjectSettings.globalize_path(path) if path.begins_with("res://") or path.begins_with("user://") else path
	if not FileAccess.file_exists(global_path):
		return {}
	var parsed: Variant = JSON.parse_string(FileAccess.get_file_as_string(global_path))
	return parsed if parsed is Dictionary else {}


static func history_path(workbook_id: String, history_dir: String = DEFAULT_HISTORY_DIR) -> String:
	return history_dir.path_join("%s.json" % workbook_id.sha256_text())


static func load_history(workbook_id: String, history_dir: String = DEFAULT_HISTORY_DIR) -> Dictionary:
	if workbook_id.is_empty():
		return {}
	var path := history_path(workbook_id, history_dir)
	return read_json(path)
