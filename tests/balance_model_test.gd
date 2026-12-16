extends Node
## Automated headless test suite for Excel Balance schema, 3-way merge,
## validation, atomic save/rollback, dirty-cache protection, and cache sync.

const Model := preload("res://addons/excel_balance/balance_model.gd")
const BalanceSchema := preload("res://addons/excel_balance/balance_schema.gd")
const ItemDataRes := preload("res://demo/scripts/item_data.gd")
const ShopDataRes := preload("res://demo/scripts/shop_data.gd")

var _passed := 0
var _failed := 0


func _ready() -> void:
	_test_schema_validation()
	_test_demo_catalog_load()
	_test_merge_history_and_conflicts()
	_test_column_matrix_and_custom_validation()
	_test_save_undo_dirty_guard_and_rollback()

	print("Excel Balance Godot Tests: %d passed, %d failed." % [_passed, _failed])
	get_tree().quit(0 if _failed == 0 else 1)


func _check(condition: bool, message: String) -> void:
	if condition:
		_passed += 1
	else:
		_failed += 1
		printerr("FAIL: ", message)


func _test_schema_validation() -> void:
	var bad_empty := BalanceSchema.validate_schema({})
	_check(not (bad_empty.errors as Array).is_empty(), "Empty schema must fail validation")

	var bad_ref := BalanceSchema.validate_schema({
		"schema_version": 1,
		"sheets": [{
			"id": "units",
			"title": "Units",
			"folder": "res://demo/data/items",
			"columns": [
				{"field": "id", "label": "ID", "type": "id"},
				{"field": "weapon_id", "label": "Weapon", "type": "ref", "ref_sheet": "missing_sheet"},
			],
		}],
	})
	_check(not (bad_ref.errors as Array).is_empty(), "Schema referencing unknown ref_sheet must fail")

	var valid := BalanceSchema.load_from_file("res://balance_schema.json")
	_check((valid.errors as Array).is_empty(), "Demo balance_schema.json must load with zero errors: %s" % [valid.errors])


func _test_demo_catalog_load() -> void:
	var model := Model.new()
	model.load_catalog("res://balance_schema.json")
	_check(model.errors.is_empty(), "Demo catalog loads cleanly: %s" % [model.errors])
	_check(model.resources.get("items", {}).size() == 6, "Expected 6 demo items")
	_check(model.resources.get("enemies", {}).size() == 5, "Expected 5 demo enemies")
	_check(model.resources.get("shops", {}).size() == 3, "Expected 3 demo shops")
	var doc := model.document()
	_check(doc.data.items.iron_sword.buy_price == 120, "iron_sword buy_price reads as 120")
	_check(doc.data.shops.village_general.item_prices.health_potion == 40, "village_general health_potion matrix price reads as 40")


func _make_fixture() -> Model:
	var model := Model.new()
	var ok := model.set_schema({
		"schema_version": 1,
		"title": "Fixture",
		"validator_script": "res://demo/scripts/demo_balance_validator.gd",
		"sheets": [
			{
				"id": "items",
				"title": "Items",
				"folder": "user://unused_items",
				"columns": [
					{"field": "id", "label": "Item ID", "type": "id"},
					{"field": "display_name", "label": "Display Name", "type": "string", "required": true, "read_only": true},
					{"field": "category", "label": "Category", "type": "enum", "values": ["weapon", "consumable"]},
					{"field": "buy_price", "label": "Buy Price", "type": "int", "min": 0, "max": 1000000},
					{"field": "sell_price", "label": "Sell Price", "type": "int", "min": 0, "max": 1000000},
					{"field": "weight", "label": "Weight", "type": "float", "min": 0.0, "max": 100.0, "decimals": 2},
					{"field": "stackable", "label": "Stackable", "type": "bool"},
					{"field": "max_stack", "label": "Max Stack", "type": "int", "min": 1, "max": 99},
					{"field": "tags", "label": "Tags", "type": "string_list"},
				],
			},
			{
				"id": "shops",
				"title": "Shops",
				"folder": "user://unused_shops",
				"columns": [
					{"field": "id", "label": "Shop ID", "type": "id"},
					{"field": "display_name", "label": "Shop Name", "type": "string", "required": true},
					{"field": "featured_item_id", "label": "Featured Item", "type": "ref", "ref_sheet": "items", "allow_empty": true},
				],
			},
		],
		"matrices": [
			{
				"id": "shop_prices",
				"title": "Shop Prices",
				"row_sheet": "shops",
				"col_sheet": "items",
				"dict_field": "item_prices",
				"min": -1000000,
				"max": 1000000,
			},
		],
	})
	_check(ok, "Fixture schema validates cleanly: %s" % [model.errors])

	var item := ItemDataRes.new()
	item.id = &"sword"
	item.display_name = "Test Sword"
	item.category = "weapon"
	item.buy_price = 100
	item.sell_price = 50
	item.weight = 3.25
	item.stackable = false
	item.max_stack = 1
	item.tags = ["melee"]

	var shop := ShopDataRes.new()
	shop.id = &"market"
	shop.display_name = "Test Shop"
	shop.featured_item_id = &"sword"
	shop.item_prices = {"sword": 110}

	model.resources = {"items": {"sword": item}, "shops": {"market": shop}}
	return model


func _make_payload(model: Model) -> Dictionary:
	var data: Dictionary = model.document().data
	return {
		"format": 1,
		"workbook_id": "11111111-2222-3333-4444-555555555555",
		"baseline": data.duplicate(true),
		"data": data.duplicate(true),
	}


func _test_merge_history_and_conflicts() -> void:
	_check(
		not Model.same(999999, 1000000.0) and not Model.same(999999.99, 1000000.0) and Model.same(42, 42.0),
		"Numeric equality distinguishes 1-unit changes at 1e6 while matching JSON float/int"
	)

	var model := _make_fixture()
	var payload := _make_payload(model)

	# 1. Identical import produces zero steps
	var noop := model.plan(payload)
	_check(noop.errors.is_empty() and noop.steps.is_empty(), "Identical workbook produces no changes")

	# 2. First edit succeeds
	payload.data.items.sword.buy_price = 120
	var first := model.plan(payload)
	_check(first.errors.is_empty() and first.steps.size() == 1, "Single price change creates 1 step")
	model._update(first.steps, true)

	# 3. Consecutive edit uses saved history
	payload.data.items.sword.buy_price = 140
	var second := model.plan(payload, first.history)
	_check(second.errors.is_empty() and second.steps.size() == 1 and int(second.steps[0].after) == 140,
		"Consecutive edit on same workbook uses saved history")

	# 4. Reverting back to original exported value still creates a step
	payload.data.items.sword.buy_price = 100
	var reverted := model.plan(payload, first.history)
	_check(reverted.errors.is_empty() and reverted.steps.size() == 1 and int(reverted.steps[0].after) == 100,
		"Reverting cell back to original exported value is detected as a change")

	# 5. 3-way conflict blocks batch when both Godot and Excel edit the same field
	model.resources.items.sword.buy_price = 180
	var conflict := model.plan(payload, first.history)
	_check(not conflict.errors.is_empty(), "3-way conflict rejects batch")
	model.resources.items.sword.buy_price = 120

	# 6. Untouched Excel cell preserves edits made inside Godot
	payload.data.items.sword.buy_price = 120
	model.resources.shops.market.display_name = "Renamed In Godot"
	var preserved := model.plan(payload, first.history)
	_check(preserved.errors.is_empty() and preserved.steps.is_empty(),
		"Untouched spreadsheet cells do not overwrite newer Godot edits")

	# 7. Read-only column rejects Excel edits
	payload.data.items.sword.display_name = "Edited In Excel"
	var ro_err := model.plan(payload, first.history)
	_check(not ro_err.errors.is_empty(), "Editing a read_only column in Excel is rejected")


func _test_column_matrix_and_custom_validation() -> void:
	var model := _make_fixture()

	# Custom validator: sell_price > buy_price
	var p1 := _make_payload(model)
	p1.data.items.sword.sell_price = 150
	_check(not model.plan(p1).errors.is_empty(), "Custom validator rejects sell_price > buy_price")

	# Custom validator: non-stackable with max_stack != 1
	var p2 := _make_payload(model)
	p2.data.items.sword.max_stack = 5
	_check(not model.plan(p2).errors.is_empty(), "Custom validator rejects non-stackable item with max_stack > 1")

	# Broken ref
	var p3 := _make_payload(model)
	p3.data.shops.market.featured_item_id = "nonexistent_item"
	_check(not model.plan(p3).errors.is_empty(), "Ref validation rejects unknown item ID")

	# Invalid enum
	var p4 := _make_payload(model)
	p4.data.items.sword.category = "spaceship"
	_check(not model.plan(p4).errors.is_empty(), "Enum validation rejects unknown category")

	# Decimal precision overflow
	var p5 := _make_payload(model)
	p5.data.items.sword.weight = 1.234
	_check(not model.plan(p5).errors.is_empty(), "Float validation rejects > 2 decimal places")

	# Invalid matrix item ID
	var p6 := _make_payload(model)
	p6.data.shops.market.item_prices = {"ghost_item": 50}
	_check(not model.plan(p6).errors.is_empty(), "Matrix validation rejects unknown column ID")


func _test_save_undo_dirty_guard_and_rollback() -> void:
	var model := _make_fixture()
	var folder := "user://excel_balance_test_%d" % Time.get_ticks_usec()
	DirAccess.make_dir_recursive_absolute(folder)

	for sid in model.resources:
		for rec_id in model.resources[sid]:
			var res: Resource = model.resources[sid][rec_id]
			var path := folder.path_join("%s_%s.tres" % [sid, rec_id])
			_check(ResourceSaver.save(res, path) == OK, "Saved isolated test resource %s" % path)
			res.take_over_path(path)

	var item_path: String = model.resources.items.sword.resource_path
	var shop_path: String = model.resources.shops.market.resource_path
	var cached_item: ItemDataRes = load(item_path)
	var cached_shop: ShopDataRes = load(shop_path)

	# Reload disk view independently (simulating load_catalog)
	model.resources.items.sword = ResourceLoader.load(item_path, "", ResourceLoader.CACHE_MODE_IGNORE_DEEP)
	model.resources.shops.market = ResourceLoader.load(shop_path, "", ResourceLoader.CACHE_MODE_IGNORE_DEEP)

	var payload := _make_payload(model)
	payload.data.items.sword.buy_price = 175
	payload.data.items.sword.tags = ["melee", "upgraded"]
	payload.data.shops.market.item_prices = {"sword": 190}
	var planned := model.plan(payload)
	_check(planned.errors.is_empty() and planned.steps.size() == 3, "Planned 3 multi-resource changes")

	# Apply and verify disk + preloaded cache synchronization
	var apply_errs := model.apply_steps(planned.steps)
	_check(apply_errs.is_empty(), "apply_steps succeeded: %s" % [apply_errs])
	_check(cached_item.buy_price == 175 and load(item_path).buy_price == 175, "Cached ItemData buy_price synced")
	_check(Array(cached_item.tags) == ["melee", "upgraded"],
		"Typed Array[String] tags synced cleanly")
	_check(int(cached_shop.item_prices.get("sword", 0)) == 190, "Cached ShopData matrix dictionary synced")

	# Undo restores original values on disk and in cache
	var undo_errs := model.apply_steps(planned.steps, false)
	_check(undo_errs.is_empty(), "Undo apply_steps succeeded: %s" % [undo_errs])
	_check(cached_item.buy_price == 100 and int(cached_shop.item_prices.get("sword", 0)) == 110,
		"Undo restored original values in cache and on disk")

	# Dirty-cache guard: unsaved change in live cached resource blocks apply
	cached_item.display_name = "Unsaved Inspector Change"
	var dirty_errs := model.apply_steps(planned.steps)
	_check(not dirty_errs.is_empty() and cached_item.buy_price == 100,
		"Unsaved Inspector edit blocks apply without modifying buy_price")
	cached_item.display_name = model.resources.items.sword.display_name

	# Atomic rollback when ResourceSaver fails
	var before_item_bytes := FileAccess.get_file_as_bytes(item_path)
	var before_shop_bytes := FileAccess.get_file_as_bytes(shop_path)
	var call_count := [0]
	var failing_save := func(res: Resource, path: String) -> Error:
		call_count[0] += 1
		if call_count[0] == 1:
			return ResourceSaver.save(res, path)
		return ERR_CANT_CREATE

	var rollback_errs := model.apply_steps(planned.steps, true, failing_save)
	_check(not rollback_errs.is_empty(), "Partial save failure reports error")
	_check(FileAccess.get_file_as_bytes(item_path) == before_item_bytes, "First saved file bytes rolled back cleanly")
	_check(FileAccess.get_file_as_bytes(shop_path) == before_shop_bytes, "Second file bytes remain untouched")
	_check(cached_item.buy_price == 100 and int(cached_shop.item_prices.get("sword", 0)) == 110,
		"In-memory cached resources restored after rollback")

	# Cleanup user:// test folder
	for f in DirAccess.get_files_at(folder):
		DirAccess.remove_absolute(folder.path_join(f))
	DirAccess.remove_absolute(folder)
