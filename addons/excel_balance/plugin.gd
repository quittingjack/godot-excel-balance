@tool
extends EditorPlugin
## Registers the Excel Balance bottom dock and Project -> Tools -> Excel Balance shortcut.

const BalanceSchema := preload("res://addons/excel_balance/balance_schema.gd")
const PANEL_SCENE := preload("res://addons/excel_balance/panel.tscn")
const DOCK_TITLE := "Excel Balance"

var panel: Control


func _enter_tree() -> void:
	_ensure_project_settings()
	panel = PANEL_SCENE.instantiate()
	panel.undo_redo = get_undo_redo()
	add_control_to_bottom_panel(panel, DOCK_TITLE)
	add_tool_menu_item(DOCK_TITLE, _show_panel)


func _ensure_project_settings() -> void:
	if not ProjectSettings.has_setting(BalanceSchema.SETTING_SCHEMA_PATH):
		ProjectSettings.set_setting(BalanceSchema.SETTING_SCHEMA_PATH, BalanceSchema.DEFAULT_SCHEMA_PATH)
	ProjectSettings.set_initial_value(BalanceSchema.SETTING_SCHEMA_PATH, BalanceSchema.DEFAULT_SCHEMA_PATH)
	ProjectSettings.add_property_info({
		"name": BalanceSchema.SETTING_SCHEMA_PATH,
		"type": TYPE_STRING,
		"hint": PROPERTY_HINT_FILE,
		"hint_string": "*.json",
	})

	if not ProjectSettings.has_setting(BalanceSchema.SETTING_DEFAULT_WORKBOOK):
		ProjectSettings.set_setting(BalanceSchema.SETTING_DEFAULT_WORKBOOK, BalanceSchema.DEFAULT_WORKBOOK_PATH)
	ProjectSettings.set_initial_value(BalanceSchema.SETTING_DEFAULT_WORKBOOK, BalanceSchema.DEFAULT_WORKBOOK_PATH)
	ProjectSettings.add_property_info({
		"name": BalanceSchema.SETTING_DEFAULT_WORKBOOK,
		"type": TYPE_STRING,
		"hint": PROPERTY_HINT_FILE,
		"hint_string": "*.xlsx",
	})


func _show_panel() -> void:
	make_bottom_panel_item_visible(panel)


func _exit_tree() -> void:
	remove_tool_menu_item(DOCK_TITLE)
	if panel != null:
		remove_control_from_bottom_panel(panel)
		panel.queue_free()
		panel = null
