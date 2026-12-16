@tool
extends RefCounted
## Optional project-specific cross-field validation hook referenced by balance_schema.json.


static func validate_catalog(records: Dictionary, _resources: Dictionary) -> Array[String]:
	var errors: Array[String] = []
	var items: Dictionary = records.get("items", {})
	for item_id in items:
		var item: Dictionary = items[item_id]
		var buy_price := int(item.get("buy_price", 0))
		var sell_price := int(item.get("sell_price", 0))
		if buy_price > 0 and sell_price > buy_price:
			errors.append(
				"items/%s: sell_price (%d) cannot exceed buy_price (%d) — players would exploit infinite gold." % [item_id, sell_price, buy_price]
			)
		if not bool(item.get("stackable", false)) and int(item.get("max_stack", 1)) != 1:
			errors.append(
				"items/%s: non-stackable items must have max_stack = 1 (got %d)." % [item_id, int(item.get("max_stack", 1))]
			)
	return errors
