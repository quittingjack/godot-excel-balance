@tool
extends RefCounted
## Loads and validates balance_schema.json configurations for Excel Balance.

const BalanceIO := preload("res://addons/excel_balance/balance_io.gd")

const SETTING_SCHEMA_PATH := "excel_balance/schema_path"
const SETTING_DEFAULT_WORKBOOK := "excel_balance/default_workbook"
const DEFAULT_SCHEMA_PATH := "res://balance_schema.json"
const DEFAULT_WORKBOOK_PATH := "res://demo/balance_workbook.xlsx"

const SUPPORTED_COLUMN_TYPES := [
	"id",
	"string",
	"int",
	"float",
	"bool",
	"enum",
	"ref",
	"string_list",
	"formula",
]


static func resolve_schema_path(explicit_path: String = "") -> String:
	var trimmed := explicit_path.strip_edges()
	if not trimmed.is_empty():
		return trimmed
	if ProjectSettings.has_setting(SETTING_SCHEMA_PATH):
		var configured := str(ProjectSettings.get_setting(SETTING_SCHEMA_PATH, "")).strip_edges()
		if not configured.is_empty():
			return configured
	return DEFAULT_SCHEMA_PATH


static func resolve_default_workbook() -> String:
	if ProjectSettings.has_setting(SETTING_DEFAULT_WORKBOOK):
		var configured := str(ProjectSettings.get_setting(SETTING_DEFAULT_WORKBOOK, "")).strip_edges()
		if not configured.is_empty():
			return configured
	return DEFAULT_WORKBOOK_PATH


static func load_from_file(path: String) -> Dictionary:
	var resolved := resolve_schema_path(path)
	var global_path := ProjectSettings.globalize_path(resolved) if resolved.begins_with("res://") or resolved.begins_with("user://") else resolved
	if not FileAccess.file_exists(global_path):
		return {"schema": {}, "errors": ["Schema file not found: %s" % resolved]}
	var raw_text := FileAccess.get_file_as_string(global_path)
	var json := JSON.new()
	var err := json.parse(raw_text)
	if err != OK:
		return {
			"schema": {},
			"errors": ["Invalid JSON in schema '%s' at line %d: %s" % [resolved, json.get_error_line(), json.get_error_message()]],
		}
	if not (json.data is Dictionary):
		return {"schema": {}, "errors": ["Schema root must be a JSON object: %s" % resolved]}
	return validate_schema(json.data)


static func validate_schema(raw: Dictionary) -> Dictionary:
	var errors: Array[String] = []
	var schema := raw.duplicate(true)
	if int(schema.get("schema_version", 1)) != 1:
		errors.append("Unsupported schema_version (expected 1).")
	var sheets_val: Variant = schema.get("sheets", [])
	if not (sheets_val is Array) or (sheets_val as Array).is_empty():
		errors.append("Schema must define a non-empty 'sheets' array.")
		return {"schema": {}, "errors": errors}

	var seen_sheet_ids := {}
	var seen_titles := {}
	var normalized_sheets: Array = []

	for s_idx in (sheets_val as Array).size():
		var entry: Variant = sheets_val[s_idx]
		if not (entry is Dictionary):
			errors.append("sheets[%d] must be an object." % s_idx)
			continue
		var sdef: Dictionary = (entry as Dictionary).duplicate(true)
		var sid := str(sdef.get("id", "")).strip_edges()
		var title := str(sdef.get("title", "")).strip_edges()
		var folder := str(sdef.get("folder", "")).strip_edges()
		if sid.is_empty():
			errors.append("sheets[%d] is missing a non-empty 'id'." % s_idx)
		elif seen_sheet_ids.has(sid):
			errors.append("Duplicate sheet id '%s'." % sid)
		else:
			seen_sheet_ids[sid] = true

		if title.is_empty():
			errors.append("Sheet '%s' is missing a non-empty 'title'." % sid)
		elif seen_titles.has(title) or title in ["Guide", "References", "_baseline", "_choices"]:
			errors.append("Sheet title '%s' is reserved or duplicated." % title)
		else:
			seen_titles[title] = true

		if folder.is_empty():
			errors.append("Sheet '%s' is missing a 'folder' path." % sid)

		if not sdef.has("id_field"):
			sdef["id_field"] = "id"

		var cols_val: Variant = sdef.get("columns", [])
		if not (cols_val is Array) or (cols_val as Array).is_empty():
			errors.append("Sheet '%s' must define a non-empty 'columns' array." % sid)
			continue

		var id_col_count := 0
		var seen_fields := {}
		var seen_labels := {}
		for c_idx in (cols_val as Array).size():
			var col_var: Variant = cols_val[c_idx]
			if not (col_var is Dictionary):
				errors.append("Sheet '%s' columns[%d] must be an object." % [sid, c_idx])
				continue
			var col: Dictionary = col_var
			var field_name := str(col.get("field", "")).strip_edges()
			var label := str(col.get("label", "")).strip_edges()
			var ctype := str(col.get("type", "")).strip_edges()
			if field_name.is_empty():
				errors.append("Sheet '%s' columns[%d] is missing 'field'." % [sid, c_idx])
			elif seen_fields.has(field_name):
				errors.append("Sheet '%s' has duplicate column field '%s'." % [sid, field_name])
			else:
				seen_fields[field_name] = true

			if label.is_empty():
				errors.append("Sheet '%s' column '%s' is missing 'label'." % [sid, field_name])
			elif seen_labels.has(label):
				errors.append("Sheet '%s' has duplicate column label '%s'." % [sid, label])
			else:
				seen_labels[label] = true

			if not SUPPORTED_COLUMN_TYPES.has(ctype):
				errors.append("Sheet '%s' column '%s' has unsupported type '%s'." % [sid, field_name, ctype])
			if ctype == "id":
				id_col_count += 1
			elif ctype == "enum":
				var has_values: bool = col.get("values") is Array and not (col["values"] as Array).is_empty()
				var has_map: bool = col.get("enum_map") is Dictionary and not (col["enum_map"] as Dictionary).is_empty()
				if not has_values and not has_map:
					errors.append("Sheet '%s' enum column '%s' requires 'values' or 'enum_map'." % [sid, field_name])
			elif ctype == "formula":
				if str(col.get("formula", "")).strip_edges().is_empty():
					errors.append("Sheet '%s' formula column '%s' requires a 'formula' expression." % [sid, field_name])
		if id_col_count != 1:
			errors.append("Sheet '%s' must contain exactly one column with type 'id' (found %d)." % [sid, id_col_count])

		normalized_sheets.append(sdef)

	# Cross-check ref_sheet targets after collecting all sheet IDs
	for sdef in normalized_sheets:
		var sid: String = sdef["id"]
		for col in sdef["columns"]:
			var ref_sheet := str(col.get("ref_sheet", "")).strip_edges()
			if col.get("type") == "ref":
				if ref_sheet.is_empty() or not seen_sheet_ids.has(ref_sheet):
					errors.append("Sheet '%s' ref column '%s' references unknown sheet '%s'." % [sid, col.get("field", ""), ref_sheet])
			elif col.get("type") == "string_list" and not ref_sheet.is_empty():
				if not seen_sheet_ids.has(ref_sheet):
					errors.append("Sheet '%s' string_list column '%s' references unknown sheet '%s'." % [sid, col.get("field", ""), ref_sheet])

	# Validate optional matrices
	var matrices_val: Variant = schema.get("matrices", [])
	var normalized_matrices: Array = []
	if matrices_val is Array:
		for m_idx in (matrices_val as Array).size():
			var m_var: Variant = matrices_val[m_idx]
			if not (m_var is Dictionary):
				errors.append("matrices[%d] must be an object." % m_idx)
				continue
			var mdef: Dictionary = (m_var as Dictionary).duplicate(true)
			var mtitle := str(mdef.get("title", "")).strip_edges()
			var row_sheet := str(mdef.get("row_sheet", "")).strip_edges()
			var col_sheet := str(mdef.get("col_sheet", "")).strip_edges()
			var dict_field := str(mdef.get("dict_field", "")).strip_edges()
			if mtitle.is_empty() or seen_titles.has(mtitle) or mtitle in ["Guide", "References", "_baseline", "_choices"]:
				errors.append("Matrix '%s' has a missing, reserved, or duplicate title." % mtitle)
			else:
				seen_titles[mtitle] = true
			if not seen_sheet_ids.has(row_sheet):
				errors.append("Matrix '%s' references unknown row_sheet '%s'." % [mtitle, row_sheet])
			if not seen_sheet_ids.has(col_sheet):
				errors.append("Matrix '%s' references unknown col_sheet '%s'." % [mtitle, col_sheet])
			if dict_field.is_empty():
				errors.append("Matrix '%s' is missing 'dict_field'." % mtitle)
			normalized_matrices.append(mdef)
	elif matrices_val != null:
		errors.append("'matrices' must be an array when provided.")

	schema["schema_version"] = 1
	schema["sheets"] = normalized_sheets
	schema["matrices"] = normalized_matrices
	return {"schema": schema, "errors": errors}
