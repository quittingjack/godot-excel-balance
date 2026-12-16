extends Control
## Interactive RPG balance viewer demonstrating live Godot .tres Resources synced via Excel Balance.

const ITEMS_DIR := "res://demo/data/items"
const ENEMIES_DIR := "res://demo/data/enemies"
const SHOPS_DIR := "res://demo/data/shops"
const WORKBOOK_PATH := "res://demo/balance_workbook.xlsx"
const ItemDataRes := preload("res://demo/scripts/item_data.gd")
const EnemyDataRes := preload("res://demo/scripts/enemy_data.gd")
const ShopDataRes := preload("res://demo/scripts/shop_data.gd")

var _items: Dictionary = {}
var _enemies: Dictionary = {}
var _shops: Dictionary = {}


func _ready() -> void:
	%ReloadButton.pressed.connect(reload_all)
	%OpenWorkbookButton.pressed.connect(_open_workbook)
	reload_all()


func reload_all() -> void:
	_items = _load_folder(ITEMS_DIR)
	_enemies = _load_folder(ENEMIES_DIR)
	_shops = _load_folder(SHOPS_DIR)

	_populate_items_tree()
	_populate_enemies_tree()
	_populate_shops_tree()
	_populate_matrix_tree()
	_update_summary()


func _load_folder(folder: String) -> Dictionary:
	var result := {}
	var files := ResourceLoader.list_directory(folder)
	files.sort()
	for file_name in files:
		if not file_name.ends_with(".tres"):
			continue
		var full_path := folder.path_join(file_name)
		var res := ResourceLoader.load(full_path, "", ResourceLoader.CACHE_MODE_IGNORE_DEEP)
		if res != null and res.get("id") != null:
			result[str(res.get("id"))] = res
	return result


func _setup_tree(tree: Tree, headers: Array[String], ratios: Array[int] = []) -> TreeItem:
	tree.clear()
	tree.columns = headers.size()
	tree.column_titles_visible = true
	tree.hide_root = true
	tree.select_mode = Tree.SELECT_ROW
	for i in headers.size():
		tree.set_column_title(i, headers[i])
		tree.set_column_expand(i, true)
		if i < ratios.size():
			tree.set_column_expand_ratio(i, ratios[i])
		tree.set_column_clip_content(i, true)
	return tree.create_item()


func _populate_items_tree() -> void:
	var headers: Array[String] = [
		"ID", "Display Name", "Category", "Rarity",
		"Buy", "Sell", "ATK", "DEF", "Heal", "Weight", "Stack", "Tags"
	]
	var ratios: Array[int] = [3, 3, 2, 2, 1, 1, 1, 1, 1, 1, 1, 3]
	var items_tree: Tree = %ItemsTree
	var root := _setup_tree(items_tree, headers, ratios)
	var ids := _items.keys()
	ids.sort()
	for id in ids:
		var item: ItemDataRes = _items[id]
		var row: TreeItem = items_tree.create_item(root)
		var stack_text := ("x%d" % item.max_stack) if item.stackable else "No"
		var values := [
			str(item.id),
			item.display_name,
			item.category,
			item.rarity,
			str(item.buy_price),
			str(item.sell_price),
			str(item.attack_bonus),
			str(item.defense_bonus),
			str(item.heal_amount),
			"%.2f" % item.weight,
			stack_text,
			", ".join(item.tags),
		]
		for col in values.size():
			row.set_text(col, values[col])
			if col in [4, 5, 6, 7, 8, 9]:
				row.set_text_alignment(col, HORIZONTAL_ALIGNMENT_RIGHT)
			elif col == 10:
				row.set_text_alignment(col, HORIZONTAL_ALIGNMENT_CENTER)
		_tint_rarity(row, 3, item.rarity)


func _populate_enemies_tree() -> void:
	var headers: Array[String] = [
		"ID", "Enemy Name", "Archetype", "Lv", "Max HP",
		"ATK", "DEF", "Speed", "XP", "Gold", "Boss", "Drop Item", "Drop %"
	]
	var ratios: Array[int] = [3, 3, 2, 1, 1, 1, 1, 1, 1, 1, 1, 3, 1]
	var enemies_tree: Tree = %EnemiesTree
	var root := _setup_tree(enemies_tree, headers, ratios)
	var ids := _enemies.keys()
	ids.sort()
	for id in ids:
		var enemy: EnemyDataRes = _enemies[id]
		var row: TreeItem = enemies_tree.create_item(root)
		var drop_id := str(enemy.drop_item_id)
		var drop_label := drop_id
		if _items.has(drop_id):
			drop_label = "%s (%s)" % [_items[drop_id].display_name, drop_id]
		var values := [
			str(enemy.id),
			enemy.display_name,
			enemy.archetype,
			str(enemy.level),
			str(enemy.max_hp),
			str(enemy.attack),
			str(enemy.defense),
			"%.2f" % enemy.move_speed,
			str(enemy.xp_reward),
			str(enemy.gold_reward),
			"Yes" if enemy.is_boss else "No",
			drop_label if not drop_label.is_empty() else "—",
			"%d%%" % roundi(enemy.drop_chance * 100.0),
		]
		for col in values.size():
			row.set_text(col, values[col])
			if col in [3, 4, 5, 6, 7, 8, 9, 12]:
				row.set_text_alignment(col, HORIZONTAL_ALIGNMENT_RIGHT)
		if enemy.is_boss:
			row.set_custom_color(1, Color(0.98, 0.75, 0.35))
			row.set_custom_color(10, Color(0.98, 0.45, 0.45))


func _populate_shops_tree() -> void:
	var headers: Array[String] = [
		"ID", "Shop Name", "Restock (Days)", "Buy Markup",
		"Sell Markdown", "Open At Start", "Featured Item", "Items Priced"
	]
	var ratios: Array[int] = [2, 3, 2, 2, 2, 2, 3, 2]
	var shops_tree: Tree = %ShopsTree
	var root := _setup_tree(shops_tree, headers, ratios)
	var ids := _shops.keys()
	ids.sort()
	for id in ids:
		var shop: ShopDataRes = _shops[id]
		var row: TreeItem = shops_tree.create_item(root)
		var feat_id := str(shop.featured_item_id)
		var feat_label: String = str(_items[feat_id].display_name) if _items.has(feat_id) else feat_id
		var values := [
			str(shop.id),
			shop.display_name,
			str(shop.restock_days),
			"%.2fx" % shop.buy_markup,
			"%.2fx" % shop.sell_markdown,
			"Yes" if shop.open_at_start else "No",
			feat_label if not feat_label.is_empty() else "—",
			str(shop.item_prices.size()),
		]
		for col in values.size():
			row.set_text(col, values[col])
			if col in [2, 3, 4, 7]:
				row.set_text_alignment(col, HORIZONTAL_ALIGNMENT_RIGHT)


func _populate_matrix_tree() -> void:
	var item_ids := _items.keys()
	item_ids.sort()
	var headers: Array[String] = ["Shop"]
	var ratios: Array[int] = [3]
	for iid in item_ids:
		headers.append(_items[iid].display_name)
		ratios.append(2)
	var matrix_tree: Tree = %MatrixTree
	var root := _setup_tree(matrix_tree, headers, ratios)
	var shop_ids := _shops.keys()
	shop_ids.sort()
	for sid in shop_ids:
		var shop: ShopDataRes = _shops[sid]
		var row: TreeItem = matrix_tree.create_item(root)
		row.set_text(0, "%s (%s)" % [shop.display_name, sid])
		for idx in item_ids.size():
			var iid: String = item_ids[idx]
			var col := idx + 1
			row.set_text_alignment(col, HORIZONTAL_ALIGNMENT_CENTER)
			if shop.item_prices.has(iid) and int(shop.item_prices[iid]) > 0:
				row.set_text(col, "%d g" % int(shop.item_prices[iid]))
				row.set_custom_color(col, Color(0.55, 0.92, 0.68))
			else:
				row.set_text(col, "Not Sold")
				row.set_custom_color(col, Color(0.55, 0.58, 0.65))


func _tint_rarity(row: TreeItem, col: int, rarity: String) -> void:
	match rarity:
		"uncommon":
			row.set_custom_color(col, Color(0.45, 0.88, 0.55))
		"rare":
			row.set_custom_color(col, Color(0.45, 0.72, 1.0))
		"epic":
			row.set_custom_color(col, Color(0.78, 0.55, 0.98))
		"legendary":
			row.set_custom_color(col, Color(1.0, 0.76, 0.30))


func _update_summary() -> void:
	var active_prices := 0
	for shop in _shops.values():
		active_prices += (shop as ShopDataRes).item_prices.size()
	%ItemsStatValue.text = str(_items.size())
	%EnemiesStatValue.text = str(_enemies.size())
	%ShopsStatValue.text = str(_shops.size())
	%PricesStatValue.text = str(active_prices)
	var now := Time.get_time_string_from_system()
	%StatusLabel.text = "Loaded %d items, %d enemies, %d shops from .tres at %s  |  Workbook: %s" % [
		_items.size(), _enemies.size(), _shops.size(), now, WORKBOOK_PATH
	]


func _open_workbook() -> void:
	var full_path := ProjectSettings.globalize_path(WORKBOOK_PATH)
	if FileAccess.file_exists(full_path):
		OS.shell_open(full_path)
	else:
		%StatusLabel.text = "Workbook not found at %s — export one from the Editor dock or CLI." % full_path
