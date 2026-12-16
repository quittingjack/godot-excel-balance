@tool
class_name EnemyData
extends Resource
## Demo RPG enemy Resource synced via Excel Balance.

@export var id: StringName = &""
@export var display_name: String = ""
@export var archetype: String = "beast"
@export var level: int = 1
@export var max_hp: int = 50
@export var attack: int = 10
@export var defense: int = 5
@export var move_speed: float = 3.5
@export var xp_reward: int = 20
@export var gold_reward: int = 10
@export var is_boss: bool = false
@export var drop_item_id: StringName = &""
@export var drop_chance: float = 0.25
