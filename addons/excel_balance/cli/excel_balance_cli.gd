extends Node
## Headless CLI bridge scene for Excel Balance.
## Uses Godot's real Resource API to export, validate, and apply .tres resources.

const Model := preload("res://addons/excel_balance/balance_model.gd")
const BalanceIO := preload("res://addons/excel_balance/balance_io.gd")


func _ready() -> void:
	var args := {}
	for arg in OS.get_cmdline_user_args():
		if arg.begins_with("--") and "=" in arg:
			var sep := arg.find("=")
			args[arg.substr(2, sep - 2)] = arg.substr(sep + 1)

	var action := str(args.get("action", "check"))
	var schema_path := str(args.get("schema", ""))
	var out_path := str(args.get("out", ""))

	var model := Model.new()
	model.load_catalog(schema_path)
	var result: Dictionary

	if action == "export":
		result = model.document()
		result["errors"] = model.errors
	elif action in ["check", "apply"]:
		var payload := BalanceIO.read_json(str(args.get("input", "")))
		var workbook_id := str(payload.get("workbook_id", ""))
		result = model.plan(payload, BalanceIO.load_history(workbook_id))
		if action == "apply" and result.errors.is_empty():
			var apply_errors := model.apply_steps(result.steps)
			result.errors.append_array(apply_errors)
			if result.errors.is_empty():
				var hist_err := BalanceIO.write_json(BalanceIO.history_path(workbook_id), result.history)
				if hist_err != OK:
					result.errors.append("Resources were applied, but failed to save workbook history: %s" % error_string(hist_err))
	else:
		result = {"errors": ["Unsupported CLI action '%s' (expected export, check, or apply)." % action]}

	var write_err := BalanceIO.write_json(out_path, result)
	if write_err != OK:
		printerr("Excel Balance CLI could not write output JSON '%s': %s" % [out_path, error_string(write_err)])
	var ok := write_err == OK and (result.get("errors", []) as Array).is_empty()
	get_tree().quit(0 if ok else 1)
