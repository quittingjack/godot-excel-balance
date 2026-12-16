@tool
extends RefCounted
## Schema-driven Resource snapshot, 3-way conflict detection, validation, atomic save/rollback, and cache sync.

const BalanceSchema := preload("res://addons/excel_balance/balance_schema.gd")

const DEFAULT_INT_LIMIT := 1_000_000

var schema: Dictionary = {}
var resources: Dictionary = {} # { sheet_id: { record_id: Resource } }
var errors: Array[String] = []


func load_schema(schema_path: String = "") -> bool:
	errors.clear()
	var loaded := BalanceSchema.load_from_file(schema_path)
	var schema_errors: Array = loaded.get("errors", [])
	for msg in schema_errors:
		errors.append(str(msg))
	if not errors.is_empty():
		schema = {}
		return false
	schema = loaded.get("schema", {})
	return true


func set_schema(raw_schema: Dictionary) -> bool:
	errors.clear()
	var validated := BalanceSchema.validate_schema(raw_schema)
	var schema_errors: Array = validated.get("errors", [])
	for msg in schema_errors:
		errors.append(str(msg))
	if not errors.is_empty():
		schema = {}
		return false
	schema = validated.get("schema", {})
	return true


func load_catalog(schema_path: String = "") -> void:
	if schema.is_empty() or not schema_path.is_empty():
		if not load_schema(schema_path):
			return
	else:
		errors.clear()

	resources.clear()
	for sdef in schema.get("sheets", []):
		var sid: String = sdef["id"]
		var folder: String = sdef["folder"]
		var id_field: String = str(sdef.get("id_field", "id"))
		var expected_class: String = str(sdef.get("resource_class", "")).strip_edges()
		resources[sid] = {}
		for resource in _scan(folder):
			if not expected_class.is_empty() and not _matches_class(resource, expected_class):
				continue
			var id_val := str(_value(resource, id_field)).strip_edges()
			if id_val.is_empty() or resources[sid].has(id_val):
				errors.append("Sheet '%s': empty or duplicate ID '%s' in '%s'." % [sid, id_val, resource.resource_path])
				continue
			resources[sid][id_val] = resource


func _matches_class(resource: Resource, expected_class: String) -> bool:
	if resource.get_class() == expected_class:
		return true
	var script: Script = resource.get_script()
	while script != null:
		if String(script.get_global_name()) == expected_class:
			return true
		script = script.get_base_script()
	return false


func _scan(folder: String) -> Array[Resource]:
	var result: Array[Resource] = []
	var dir := DirAccess.open(folder)
	if dir == null:
		return result
	var files := dir.get_files()
	files.sort()
	for file in files:
		if file.ends_with(".tres"):
			# Load fresh from disk for comparison; saving synchronizes the shared cache.
			var resource := ResourceLoader.load(folder.path_join(file), "", ResourceLoader.CACHE_MODE_IGNORE_DEEP)
			if resource != null:
				result.append(resource)
	var dirs := dir.get_directories()
	dirs.sort()
	for child in dirs:
		result.append_array(_scan(folder.path_join(child)))
	return result


func _sheet_tracked_fields(sdef: Dictionary) -> Array[String]:
	var fields: Array[String] = []
	var sid: String = sdef["id"]
	for col in sdef.get("columns", []):
		var ctype: String = col["type"]
		if ctype == "id" or ctype == "formula":
			continue
		var fname: String = col["field"]
		if not fields.has(fname):
			fields.append(fname)
	for mdef in schema.get("matrices", []):
		if str(mdef.get("row_sheet", "")) == sid:
			var df: String = mdef["dict_field"]
			if not fields.has(df):
				fields.append(df)
	return fields


func _column_by_field(sdef: Dictionary, field_name: String) -> Dictionary:
	for col in sdef.get("columns", []):
		if str(col.get("field", "")) == field_name:
			return col
	return {}


func _normalize_field_value(value: Variant, col_def: Dictionary, sdef: Dictionary, field_name: String) -> Variant:
	if not col_def.is_empty():
		var ctype := str(col_def.get("type", ""))
		if ctype == "int" and (value is float or value is int) and not (value is bool) and int(value) == float(value):
			return int(value)
		if ctype == "enum" and col_def.get("enum_map") is Dictionary and (value is float or value is int) and int(value) == float(value):
			return int(value)
		return value
	# Matrix dictionary field: normalize whole float numbers from JSON back to int.
	var sid: String = sdef["id"]
	for mdef in schema.get("matrices", []):
		if str(mdef.get("row_sheet", "")) == sid and str(mdef.get("dict_field", "")) == field_name and value is Dictionary:
			var out := {}
			for k in value:
				var v: Variant = value[k]
				if (v is float or v is int) and not (v is bool) and int(v) == float(v):
					out[str(k)] = int(v)
				else:
					out[str(k)] = v
			return out
	return value


func document() -> Dictionary:
	var data := {}
	for sdef in schema.get("sheets", []):
		var sid: String = sdef["id"]
		data[sid] = {}
		var fields := _sheet_tracked_fields(sdef)
		var sheet_res: Dictionary = resources.get(sid, {})
		for rec_id in sheet_res:
			var resource: Resource = sheet_res[rec_id]
			var row := {}
			for field in fields:
				row[field] = _plain(_value(resource, field))
			data[sid][rec_id] = row
	return {"format": 1, "schema": schema.duplicate(true), "data": data}


static func _value(resource: Resource, field: String) -> Variant:
	var val: Variant = resource.get(field)
	if val == null:
		var script: Script = resource.get_script()
		if script != null:
			val = script.get_property_default_value(field)
	return val


static func _plain(value: Variant) -> Variant:
	if value is StringName:
		return str(value)
	if value is PackedStringArray:
		var arr: Array = []
		for item in value:
			arr.append(str(item))
		return arr
	if value is Array:
		var result: Array = []
		for element in value:
			result.append(_plain(element))
		return result
	if value is Dictionary:
		var result := {}
		for key in value:
			result[str(key)] = _plain(value[key])
		return result
	return value


static func same(a: Variant, b: Variant) -> bool:
	if (a is float or a is int) and (b is float or b is int):
		# Use absolute epsilon so large values (e.g. 999999 vs 1000000) never collide.
		return absf(float(a) - float(b)) < 0.000000001
	if a is bool and b is bool:
		return a == b
	if (a is bool) != (b is bool):
		return false
	if a is Array and b is Array:
		if a.size() != b.size():
			return false
		for index in a.size():
			if not same(a[index], b[index]):
				return false
		return true
	if a is Dictionary and b is Dictionary:
		if a.size() != b.size():
			return false
		for key in a:
			if not b.has(key) or not same(a[key], b[key]):
				return false
		return true
	return a == b


func plan(payload: Dictionary, history: Dictionary = {}) -> Dictionary:
	var problems: Array[String] = errors.duplicate()
	var current: Dictionary = document().data
	var baseline: Dictionary = payload.get("baseline", {})
	var desired: Dictionary = payload.get("data", {})
	var steps: Array[Dictionary] = []
	var next_history := history.duplicate(true)

	if int(payload.get("format", 0)) != 1 or str(payload.get("workbook_id", "")).strip_edges().is_empty():
		problems.append("Invalid workbook format version or missing workbook_id. Export a fresh workbook.")

	for sdef in schema.get("sheets", []):
		var sid: String = sdef["id"]
		if not (baseline.get(sid) is Dictionary) or not (desired.get(sid) is Dictionary):
			problems.append("Workbook is missing data for sheet '%s'." % sid)
			continue
		var baseline_ids: Array = (baseline[sid] as Dictionary).keys()
		var desired_ids: Array = (desired[sid] as Dictionary).keys()
		baseline_ids.sort()
		desired_ids.sort()
		if not same(baseline_ids, desired_ids):
			problems.append("Sheet '%s': ID rows cannot be added, removed, or renamed in Excel. Export a fresh workbook." % sid)
			continue

		var tracked_fields := _sheet_tracked_fields(sdef)
		for rec_id in desired_ids:
			if not current.get(sid, {}).has(rec_id):
				problems.append("'%s/%s' no longer exists in the Godot project. Export a fresh workbook." % [sid, rec_id])
				continue
			for field in tracked_fields:
				var key := "%s/%s/%s" % [sid, rec_id, field]
				if not desired[sid][rec_id].has(field) or not baseline[sid][rec_id].has(field):
					problems.append("Workbook is missing field '%s'. Export a fresh workbook." % key)
					continue
				var expected: Variant = history.get(key, baseline[sid][rec_id][field])
				var col_def := _column_by_field(sdef, field)
				var target: Variant = _normalize_field_value(desired[sid][rec_id][field], col_def, sdef, field)
				var existing: Variant = current[sid][rec_id][field]
				if same(target, expected):
					continue # Untouched spreadsheet cell preserves edits made inside Godot.
				if bool(col_def.get("read_only", false)):
					problems.append("Field '%s' is marked read_only in schema and cannot be changed via Excel." % key)
					continue
				if not same(existing, expected) and not same(existing, target):
					problems.append("Conflict on '%s': both Godot and Excel modified this field. Export a fresh workbook to resolve." % key)
					continue
				next_history[key] = _copy(target)
				if not same(existing, target):
					steps.append({
						"sheet": sid,
						"id": rec_id,
						"field": field,
						"before": _copy(existing),
						"after": _copy(target),
					})

	if problems.is_empty():
		var candidate := current.duplicate(true)
		for step in steps:
			candidate[step.sheet][step.id][step.field] = step.after
		problems.append_array(_validate(candidate))

	return {"errors": problems, "steps": steps, "history": next_history}


func _validate(candidate: Dictionary) -> Array[String]:
	var problems: Array[String] = []
	for sdef in schema.get("sheets", []):
		var sid: String = sdef["id"]
		var records: Dictionary = candidate.get(sid, {})
		for rec_id in records:
			var rec: Dictionary = records[rec_id]
			for col in sdef.get("columns", []):
				var ctype: String = col["type"]
				if ctype == "id" or ctype == "formula":
					continue
				var fname: String = col["field"]
				var val: Variant = rec.get(fname)
				var where := "%s/%s.%s" % [sid, rec_id, fname]
				problems.append_array(_validate_column_value(val, col, where, candidate))

	for mdef in schema.get("matrices", []):
		var mtitle: String = mdef["title"]
		var row_sheet: String = mdef["row_sheet"]
		var col_sheet: String = mdef["col_sheet"]
		var dict_field: String = mdef["dict_field"]
		var lo: int = int(mdef.get("min", -DEFAULT_INT_LIMIT))
		var hi: int = int(mdef.get("max", DEFAULT_INT_LIMIT))
		var col_records: Dictionary = candidate.get(col_sheet, {})
		for rid in candidate.get(row_sheet, {}):
			var mapping: Variant = candidate[row_sheet][rid].get(dict_field, {})
			if not (mapping is Dictionary):
				problems.append("Matrix '%s' (%s/%s.%s): expected Dictionary." % [mtitle, row_sheet, rid, dict_field])
				continue
			for cid in mapping:
				if not col_records.has(str(cid)):
					problems.append("Matrix '%s' (%s/%s): unknown column ID '%s'." % [mtitle, row_sheet, rid, cid])
				var price_val: Variant = mapping[cid]
				if not (price_val is int or price_val is float) or int(price_val) != float(price_val):
					problems.append("Matrix '%s' (%s/%s / %s): price must be a whole integer." % [mtitle, row_sheet, rid, cid])
				elif int(price_val) <= 0 or int(price_val) < lo or int(price_val) > hi:
					problems.append("Matrix '%s' (%s/%s / %s): active price must be a positive integer within [%d, %d]." % [mtitle, row_sheet, rid, cid, max(1, lo), hi])

	# Optional project-specific custom validator hook
	var validator_path := str(schema.get("validator_script", "")).strip_edges()
	if not validator_path.is_empty():
		var validator_script: Script = load(validator_path)
		if validator_script == null:
			problems.append("Could not load validator_script '%s'." % validator_path)
		elif validator_script.has_method("validate_catalog"):
			var custom_errors: Variant = validator_script.call("validate_catalog", candidate, resources)
			if custom_errors is Array:
				for err_msg in custom_errors:
					problems.append(str(err_msg))
		else:
			problems.append("validator_script '%s' must define static func validate_catalog(records: Dictionary, resources: Dictionary) -> Array[String]." % validator_path)

	return problems


func _validate_column_value(val: Variant, col: Dictionary, where: String, candidate: Dictionary) -> Array[String]:
	var problems: Array[String] = []
	var ctype: String = col["type"]

	if ctype == "string":
		var text := "" if val == null else str(val)
		if bool(col.get("required", false)) and text.strip_edges().is_empty():
			problems.append("%s: required text cannot be blank." % where)
	elif ctype == "int":
		if val is bool or not (val is int or val is float):
			problems.append("%s: expected an integer." % where)
		elif int(val) != float(val):
			problems.append("%s: expected a whole integer." % where)
		else:
			var iv := int(val)
			var lo := int(col.get("min", -DEFAULT_INT_LIMIT))
			var hi := int(col.get("max", DEFAULT_INT_LIMIT))
			if iv < lo or iv > hi:
				problems.append("%s: integer %d is out of range [%d, %d]." % [where, iv, lo, hi])
	elif ctype == "float":
		if val is bool or not (val is int or val is float):
			problems.append("%s: expected a number." % where)
		else:
			var fv := float(val)
			var lo := float(col.get("min", -DEFAULT_INT_LIMIT))
			var hi := float(col.get("max", DEFAULT_INT_LIMIT))
			if is_nan(fv) or is_inf(fv) or fv < lo or fv > hi:
				problems.append("%s: number %s is out of range [%s, %s]." % [where, str(fv), str(lo), str(hi)])
			elif col.has("decimals") and col["decimals"] != null:
				var decimals := int(col["decimals"])
				var factor := pow(10.0, float(decimals))
				if absf(fv * factor - roundf(fv * factor)) > 0.00001:
					problems.append("%s: exceeds maximum of %d decimal place(s)." % [where, decimals])
	elif ctype == "bool":
		if not (val is bool):
			problems.append("%s: expected a boolean." % where)
	elif ctype == "enum":
		if col.get("enum_map") is Dictionary and not (col["enum_map"] as Dictionary).is_empty():
			var allowed_vals: Array = (col["enum_map"] as Dictionary).values()
			var matched := false
			for av in allowed_vals:
				if same(val, av):
					matched = true
					break
			if not matched:
				problems.append("%s: invalid enum value '%s'." % [where, str(val)])
		else:
			var allowed: Array = col.get("values", [])
			var text := str(val)
			if not (text.is_empty() and bool(col.get("allow_empty", false))) and not allowed.has(text):
				problems.append("%s: invalid enum value '%s' (allowed: %s)." % [where, text, ", ".join(allowed)])
	elif ctype == "ref":
		var text := "" if val == null else str(val)
		var ref_sheet := str(col.get("ref_sheet", ""))
		if text.is_empty():
			if not bool(col.get("allow_empty", true)):
				problems.append("%s: reference ID is required." % where)
		elif not candidate.get(ref_sheet, {}).has(text):
			problems.append("%s: referenced ID '%s' does not exist in sheet '%s'." % [where, text, ref_sheet])
	elif ctype == "string_list":
		if not (val is Array):
			problems.append("%s: expected a list of strings." % where)
		else:
			var seen := {}
			var ref_sheet := str(col.get("ref_sheet", ""))
			for entry in val:
				var s := str(entry).strip_edges()
				if seen.has(s):
					problems.append("%s: duplicate list entry '%s'." % [where, s])
				seen[s] = true
				if not ref_sheet.is_empty() and not candidate.get(ref_sheet, {}).has(s):
					problems.append("%s: referenced ID '%s' does not exist in sheet '%s'." % [where, s, ref_sheet])
	return problems


func apply_steps(steps: Array, forward: bool = true, save_function: Callable = ResourceSaver.save) -> Array[String]:
	var problems: Array[String] = []
	var touched := {}
	var before_bytes := {}
	var previous: Dictionary = document().data

	for step in steps:
		var expected: Variant = step.before if forward else step.after
		if not previous.has(step.sheet) or not previous[step.sheet].has(step.id):
			problems.append("Target resource no longer exists: %s/%s" % [step.sheet, step.id])
			continue
		if not same(previous[step.sheet][step.id][step.field], expected):
			problems.append("Resource changed on disk before apply/undo: %s/%s.%s" % [step.sheet, step.id, step.field])
		var resource: Resource = resources[step.sheet][step.id]
		touched[resource.resource_path] = resource
	if not problems.is_empty():
		return problems

	for path in touched:
		if path == "" or not FileAccess.file_exists(path):
			problems.append("Resource has no saved path on disk: %s" % path)
			continue
		var disk: Resource = touched[path]
		var live := ResourceLoader.load(path)
		if live != null and not same(_stored(live), _stored(disk)):
			problems.append("'%s' has unsaved edits in the Godot Inspector/Editor. Save it first before applying." % path)
		before_bytes[path] = FileAccess.get_file_as_bytes(path)
	if not problems.is_empty():
		return problems

	_update(steps, forward)
	for path in touched:
		var result: int = save_function.call(touched[path], path)
		if result != OK:
			problems.append("Failed to save '%s': %s. Batch was rolled back." % [path, error_string(result)])
			break

	if not problems.is_empty():
		_update(steps, not forward)
		for path in before_bytes:
			var file := FileAccess.open(path, FileAccess.WRITE)
			if file == null:
				problems.append("Rollback failed for '%s'." % path)
			else:
				file.store_buffer(before_bytes[path])

	for path in touched:
		var cached := ResourceLoader.load(path, "", ResourceLoader.CACHE_MODE_REPLACE)
		if cached == null:
			continue
		# Text .tres saving omits default-valued properties; copy full state so cached instances stay exact.
		for property in touched[path].get_property_list():
			if int(property.usage) & PROPERTY_USAGE_STORAGE != 0 and property.name != "script":
				cached.set(property.name, _cache_value(_value(touched[path], property.name)))
		cached.emit_changed()
	return problems


func _update(steps: Array, forward: bool) -> void:
	for step in steps:
		var target: Variant = step.after if forward else step.before
		_set_typed_value(resources[step.sheet][step.id], step.field, target)


static func _set_typed_value(resource: Resource, field: String, value: Variant) -> void:
	var prop_info := {}
	for property in resource.get_property_list():
		if property.name == field:
			prop_info = property
			break
	if prop_info.is_empty():
		resource.set(field, _copy(value))
		return

	var ptype: int = int(prop_info.type)
	match ptype:
		TYPE_STRING_NAME:
			resource.set(field, StringName("" if value == null else str(value)))
		TYPE_STRING:
			resource.set(field, "" if value == null else str(value))
		TYPE_INT:
			resource.set(field, int(value))
		TYPE_FLOAT:
			resource.set(field, float(value))
		TYPE_BOOL:
			resource.set(field, bool(value))
		TYPE_PACKED_STRING_ARRAY:
			var psa := PackedStringArray()
			if value is Array:
				for item in value:
					psa.append(str(item))
			resource.set(field, psa)
		TYPE_ARRAY:
			var current_val: Variant = _value(resource, field)
			if current_val is Array and (current_val as Array).is_typed():
				var elem_type: int = (current_val as Array).get_typed_builtin()
				if elem_type == TYPE_STRING_NAME:
					var arr_sn: Array[StringName] = []
					for item in value:
						arr_sn.append(StringName(str(item)))
					resource.set(field, arr_sn)
				elif elem_type == TYPE_STRING:
					var arr_s: Array[String] = []
					for item in value:
						arr_s.append(str(item))
					resource.set(field, arr_s)
				else:
					var typed_arr: Array = (current_val as Array).duplicate()
					typed_arr.clear()
					for item in value:
						typed_arr.append(item)
					resource.set(field, typed_arr)
			else:
				resource.set(field, _copy(value))
		TYPE_DICTIONARY:
			var out_dict := {}
			if value is Dictionary:
				for k in value:
					var v: Variant = value[k]
					if v is float and int(v) == v:
						out_dict[str(k)] = int(v)
					else:
						out_dict[str(k)] = _copy(v)
			resource.set(field, out_dict)
		_:
			resource.set(field, _copy(value))


static func _copy(value: Variant) -> Variant:
	if value is Array or value is Dictionary:
		return value.duplicate(true)
	return value


static func _stored(resource: Resource) -> Dictionary:
	var result := {}
	for property in resource.get_property_list():
		var field: String = property.name
		if int(property.usage) & PROPERTY_USAGE_STORAGE == 0 or field == "script":
			continue
		result[field] = _stored_value(_value(resource, field))
	return result


static func _stored_value(value: Variant) -> Variant:
	if value is Resource:
		return value.resource_path if value.resource_path != "" and "::" not in value.resource_path else _stored(value)
	if value is PackedStringArray:
		var arr: Array = []
		for item in value:
			arr.append(str(item))
		return arr
	if value is Array:
		var result: Array = []
		for entry in value:
			result.append(_stored_value(entry))
		return result
	if value is Dictionary:
		var result := {}
		for key in value:
			result[str(key)] = _stored_value(value[key])
		return result
	return _plain(value)


static func _cache_value(value: Variant) -> Variant:
	if value is Resource and value.resource_path != "" and "::" not in value.resource_path:
		return ResourceLoader.load(value.resource_path)
	if value is Array:
		var result: Array = value.duplicate()
		for index in result.size():
			result[index] = _cache_value(result[index])
		return result
	return _copy(value)
