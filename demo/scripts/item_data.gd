@tool
class_name ItemData
extends Resource
## Demo RPG item Resource synced via Excel Balance.

@export var id: StringName = &""
@export var display_name: String = ""
@export var category: String = "material"
@export var rarity: String = "common"
@export var buy_price: int = 0
@export var sell_price: int = 0
@export var attack_bonus: int = 0
@export var defense_bonus: int = 0
@export var heal_amount: int = 0
@export var weight: float = 1.0
@export var stackable: bool = true
@export var max_stack: int = 1
@export var tags: Array[String] = []
