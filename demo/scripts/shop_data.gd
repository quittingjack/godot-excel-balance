@tool
class_name ShopData
extends Resource
## Demo RPG merchant shop Resource synced via Excel Balance (including 2D item_prices matrix).

@export var id: StringName = &""
@export var display_name: String = ""
@export var restock_days: int = 3
@export var buy_markup: float = 1.0
@export var sell_markdown: float = 0.5
@export var open_at_start: bool = true
@export var featured_item_id: StringName = &""
@export var item_prices: Dictionary = {}
