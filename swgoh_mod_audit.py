from __future__ import annotations

import argparse
import json
import os
from copy import copy
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from io import StringIO
from pathlib import Path
from typing import Any, Iterable

import pandas as pd
import requests
from bs4 import BeautifulSoup

ALLY_CODE_DEFAULT = ""
PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_EXPORT_DIR = PROJECT_DIR / "data_exports"
MOD_META_URL = "https://swgoh.gg/stats/mod-meta-report/"
CHARACTER_API_URL = "https://swgoh.gg/api/characters/"
HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126 Safari/537.36", "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,application/json;q=0.8,*/*;q=0.7", "Accept-Language": "en-US,en;q=0.9"}

# Excel sheet names are limited to 31 chars. The requested long name is aliased.
SHEETS = {
    "characters_summary": "characters_summary",
    "mod_detail": "mod_detail",
    "good_mods_on_secondary_characters": "good_mods_on_secondary_chars",
    "bad_mods_on_priority_characters": "bad_mods_on_priority_characters",
    "proposed_swaps": "proposed_swaps",
    "assumptions": "assumptions",
}

PRIORITY_1 = [
    "Grand Moff Tarkin", "Appo", "Scorch", "Disguised Clone Trooper", "CX-2",
    "Kelleran Beq", "Temple Guard", "Depa Billaba", "Shaak Ti", "Plo Koon",
    "Sana Starros", "Hondo Ohnaka", "Enfys Nest",
]
PRIORITY_2 = [
    "Supreme Leader Kylo Ren", "Jabba the Hutt", "Jedi Master Luke Skywalker",
    "Leia Organa", "Commander Luke Skywalker", "Darth Vader", "Emperor Palpatine",
    "Admiral Piett", "Darth Revan", "Darth Malak", "General Skywalker",
    "Bossk", "Fennec Shand",
]
ALIASES = {
    "appo": "Appo", "cc1119appo": "Appo", "scorch": "Scorch",
    "clonecommandoscorch": "Scorch", "rc1262scorch": "Scorch",
    "templeguard": "Temple Guard", "jeditempleguard": "Temple Guard",
    "vanguardtempleguard": "Temple Guard", "operative": "CX-2",
    "grandmasterluke": "Jedi Master Luke Skywalker", "glleia": "Leia Organa",
    "slkr": "Supreme Leader Kylo Ren", "jml": "Jedi Master Luke Skywalker",
    "cls": "Commander Luke Skywalker", "gas": "General Skywalker",
    "palpatine": "Emperor Palpatine",
}

BASE_ID_TO_NAME = {
    "GRANDMOFFTARKIN": "Grand Moff Tarkin",
    "APPO": "Appo",
    "SCORCH": "Scorch",
    "DISGUISEDCLONETROOPER": "Disguised Clone Trooper",
    "OPERATIVE": "CX-2",
    "KELLERANBEQ": "Kelleran Beq",
    "VANGUARDTEMPLEGUARD": "Temple Guard",
    "DEPABILLABA": "Depa Billaba",
    "SHAAKTI": "Shaak Ti",
    "PLOKOON": "Plo Koon",
    "SANASTARROS": "Sana Starros",
    "HONDO": "Hondo Ohnaka",
    "ENFYSNEST": "Enfys Nest",
    "SUPREMELEADERKYLOREN": "Supreme Leader Kylo Ren",
    "JABBATHEHUTT": "Jabba the Hutt",
    "GRANDMASTERLUKE": "Jedi Master Luke Skywalker",
    "GLLEIA": "Leia Organa",
    "COMMANDERLUKESKYWALKER": "Commander Luke Skywalker",
    "VADER": "Darth Vader",
    "EMPERORPALPATINE": "Emperor Palpatine",
    "ADMIRALPIETT": "Admiral Piett",
    "DARTHREVAN": "Darth Revan",
    "DARTHMALAK": "Darth Malak",
    "GENERALSKYWALKER": "General Skywalker",
    "BOSSK": "Bossk",
    "FENNECSHAND": "Fennec Shand",
}


DISPLAY_NAME_OVERRIDES = {
    **BASE_ID_TO_NAME,
    "4LOM": "4-LOM",
    "50RT": "50R-T",
    "AAYLASECURA": "Aayla Secura",
    "ADMINISTRATORLANDO": "Lando Calrissian",
    "ADMIRALACKBAR": "Admiral Ackbar",
    "ADMIRALRADDUS": "Admiral Raddus",
    "AHSOKATANO": "Ahsoka Tano",
    "AMILYNHOLDO": "Amilyn Holdo",
    "ANAKINKNIGHT": "Jedi Knight Anakin",
    "ARCTROOPER501ST": "501st Arc Trooper",
    "ASAJVENTRESS": "Asajj Ventress",
    "AURRA_SING": "Aurra Sing",
    "B1BATTLEDROIDV2": "B1 Battle Droid",
    "B2SUPERBATTLEDROID": "B2 Super Battle Droid",
    "BADBATCHECHO": "Echo (Bad Batch)",
    "BADBATCHHUNTER": "Hunter",
    "BADBATCHOMEGA": "Omega",
    "BADBATCHTECH": "Tech",
    "BADBATCHWRECKER": "Wrecker",
    "BARRISSOFFEE": "Barriss Offee",
    "BASTILASHAN": "Bastila Shan",
    "BASTILASHANDARK": "Bastila Shan (Fallen)",
    "BAZEMALBUS": "Baze Malbus",
    "BIGGSDARKLIGHTER": "Biggs Darklighter",
    "BOBAFETT": "Boba Fett",
    "BOBAFETTSCION": "Boba Fett, Scion of Jango",
    "BODHIROOK": "Bodhi Rook",
    "BOKATAN": "Bo-Katan Kryze",
    "BOSSK": "Bossk",
    "BOSSNASS": "Boss Nass",
    "BOUSHH": "Boushh (Leia Organa)",
    "CADBANE": "Cad Bane",
    "CALKESTIS": "Cal Kestis",
    "CANDEROUSORDO": "Canderous Ordo",
    "CAPTAINDROGAN": "Captain Drogan",
    "CAPTAINENOCH": "Captain Enoch",
    "CAPTAINREX": "Captain Rex",
    "CAPTAINTARPALS": "Captain Tarpals",
    "CARADUNE": "Cara Dune",
    "CARSONTEVA": "Carson Teva",
    "CARTHONASI": "Carth Onasi",
    "CASSIANANDOR": "Cassian Andor",
    "CC2224": "CC-2224 Cody",
    "CEREJUNDA": "Cere Junda",
    "CHEWBACCALEGENDARY": "Chewbacca",
    "CHIEFCHIRPA": "Chief Chirpa",
    "CHIEFNEBIT": "Chief Nebit",
    "CHIRRUTIMWE": "Chirrut Imwe",
    "CLONEWARSCHEWBACCA": "Clone Wars Chewbacca",
    "COLONELSTARCK": "Colonel Starck",
    "COMMANDERAHSOKA": "Commander Ahsoka Tano",
    "COMMANDERLUKESKYWALKER": "Commander Luke Skywalker",
    "COUNTDOOKU": "Count Dooku",
    "CT210408": "CT-21-0408 Echo",
    "CT5555": "CT-5555 Fives",
    "CT7567": "CT-7567 Rex",
    "DAKA": "Old Daka",
    "DARKTROOPER": "Dark Trooper",
    "DARTHBANE": "Darth Bane",
    "DASHRENDAR": "Dash Rendar",
    "DEATHTROOPERPERIDEA": "Death Trooper (Peridea)",
    "DEDRAMEERO": "Dedra Meero",
    "DIRECTORKRENNIC": "Director Krennic",
    "DOCTORAPHRA": "Doctor Aphra",
    "EETHKOTH": "Eeth Koth",
    "EIGHTHBROTHER": "Eighth Brother",
    "EMPERORSSHUTTLE": "Emperor's Shuttle",
    "EPIXFINN": "Resistance Hero Finn",
    "EPIXPOE": "Resistance Hero Poe",
    "EWOKELDER": "Ewok Elder",
    "EWOKSCOUT": "Ewok Scout",
    "EZRABRIDGERS3": "Ezra Bridger (Exile)",
    "EZRAEXILE": "Ezra Bridger (Exile)",
    "FIFTHBROTHER": "Fifth Brother",
    "FIRSTORDEREXECUTIONER": "First Order Executioner",
    "FIRSTORDEROFFICERMALE": "First Order Officer",
    "FIRSTORDERSPECIALFORCESPILOT": "First Order SF TIE Pilot",
    "FIRSTORDERTIEPILOT": "First Order TIE Pilot",
    "FIRSTORDERTROOPER": "First Order Stormtrooper",
    "FOSITHTROOPER": "Sith Trooper",
    "FULCRUMAHSOKA": "Ahsoka Tano (Fulcrum)",
    "GAMORREANGUARD": "Gamorrean Guard",
    "GARSAXON": "Gar Saxon",
    "GENERALHUX": "General Hux",
    "GENERALKENOBI": "General Kenobi",
    "GENERALSYNDULLA": "General Syndulla",
    "GEONOSIANBROODALPHA": "Geonosian Brood Alpha",
    "GEONOSIANSOLDIER": "Geonosian Soldier",
    "GEONOSIANSPY": "Geonosian Spy",
    "GRANDADMIRALTHRAWN": "Grand Admiral Thrawn",
    "GRANDMASTERYODA": "Grand Master Yoda",
    "GREEFKARGA": "Greef Karga",
    "HANSOLO": "Han Solo",
    "HERMITYODA": "Hermit Yoda",
    "HK47": "HK-47",
    "HOTHHAN": "Captain Han Solo",
    "HOTHLEIA": "Rebel Officer Leia Organa",
    "HOTHREBELSCOUT": "Hoth Rebel Scout",
    "HOTHREBELSOLDIER": "Hoth Rebel Soldier",
    "HOUNDSTOOTH": "Hound's Tooth",
    "IDENVERSIOEMPIRE": "Iden Versio",
    "IG11": "IG-11",
    "IG12": "IG-12 & Grogu",
    "IG88": "IG-88",
    "JEDIKNIGHTREVAN": "Jedi Knight Revan",
    "JEDIKNIGHTLUKE": "Jedi Knight Luke Skywalker",
    "JEDIMASTERKENOBI": "Jedi Master Kenobi",
    "JEDIKNIGHTCAL": "Jedi Knight Cal Kestis",
    "JEDIKNIGHTCONSULAR": "Jedi Consular",
    "JOLEEBINDO": "Jolee Bindo",
    "JUHANI": "Juhani",
    "JYNERSO": "Jyn Erso",
    "K2SO": "K-2SO",
    "KIADIMUNDI": "Ki-Adi-Mundi",
    "KITFISTO": "Kit Fisto",
    "KUIIL": "Kuiil",
    "KYLOREN": "Kylo Ren",
    "KYLORENUNMASKED": "Kylo Ren (Unmasked)",
    "L3_37": "L3-37",
    "LOBOT": "Lobot",
    "LORDVADER": "Lord Vader",
    "LUKESKYWALKER": "Luke Skywalker (Farmboy)",
    "MAGMATROOPER": "Magmatrooper",
    "MARAJADE": "Mara Jade, The Emperor's Hand",
    "MAUL": "Maul",
    "MAULS7": "Maul",
    "MERRIN": "Merrin",
    "MILLENNIUMFALCON": "Han's Millennium Falcon",
    "MISSIONVAO": "Mission Vao",
    "MOTHERTALZIN": "Mother Talzin",
    "NIGHTSISTERACOLYTE": "Nightsister Acolyte",
    "NIGHTSISTERINITIATE": "Nightsister Initiate",
    "NIGHTSISTERSPIRIT": "Nightsister Spirit",
    "NIGHTSISTERZOMBIE": "Nightsister Zombie",
    "NUTEGUNRAY": "Nute Gunray",
    "OLDBENKENOBI": "Obi-Wan Kenobi (Old Ben)",
    "PAO": "Pao",
    "PAPLOO": "Paploo",
    "PAZVIZSLA": "Paz Vizsla",
    "POE": "Poe Dameron",
    "POGGLETHELESSER": "Poggle the Lesser",
    "PRINCESSKNEESAA": "Princess Kneesaa",
    "PRINCESSLEIA": "Princess Leia",
    "QIRA": "Qi'ra",
    "QUIGONJINN": "Qui-Gon Jinn",
    "R2D2_LEGENDARY": "R2-D2",
    "R2D2": "R2-D2",
    "RANGETROOPER": "Range Trooper",
    "REY": "Rey (Scavenger)",
    "REYJEDITRAINING": "Rey (Jedi Training)",
    "REYGL": "Rey",
    "ROSETICO": "Rose Tico",
    "SABINEWRENS3": "Sabine Wren",
    "SAVAGEOPRESS": "Savage Opress",
    "SECOND_SISTER": "Second Sister",
    "SEVENTH_SISTER": "Seventh Sister",
    "SHORETROOPER": "Shoretrooper",
    "SITHASSASSIN": "Sith Assassin",
    "SITHMARAUDER": "Sith Marauder",
    "SITHPALPATINE": "Sith Eternal Emperor",
    "SNOWTROOPER": "Snowtrooper",
    "STARKILLER": "Starkiller",
    "STORMTROOPER": "Stormtrooper",
    "SUNFAC": "Sun Fac",
    "T3_M4": "T3-M4",
    "TALIA": "Talia",
    "TARFFUL": "Tarfful",
    "TARONMALICOS": "Taron Malicos",
    "TEEBO": "Teebo",
    "THEMANDALORIAN": "The Mandalorian",
    "THEMANDALORIANBESKARARMOR": "The Mandalorian (Beskar Armor)",
    "TIEFIGHTERPILOT": "TIE Fighter Pilot",
    "TRENCH": "Admiral Trench",
    "TUSKENCHIEFTAIN": "Tusken Chieftain",
    "TUSKENHUNTRESS": "Tusken Warrior",
    "TUSKENRAIDER": "Tusken Raider",
    "TUSKENSHAMAN": "Tusken Shaman",
    "UGNAUGHT": "Ugnaught",
    "URORRURRR": "URoRRuR'R'R",
    "VANDORCHEWBACCA": "Vandor Chewbacca",
    "VEERS": "General Veers",
    "VISASMARR": "Visas Marr",
    "WAMPA": "Wampa",
    "WATTAMBOR": "Wat Tambor",
    "WEDGEANTILLES": "Wedge Antilles",
    "YOUNGCHEWBACCA": "Vandor Chewbacca",
    "YOUNGHAN": "Young Han Solo",
    "YOUNGLANDO": "Young Lando Calrissian",
    "ZAALBAR": "Zaalbar",
    "ZAMWESELL": "Zam Wesell",
}

DISPLAY_WORDS = {
    "ADMINISTRATOR": "Administrator", "ADMIRAL": "Admiral", "AHSOKA": "Ahsoka", "ANAKIN": "Anakin",
    "ARC": "ARC", "ARMORER": "Armorer", "BATCH": "Batch", "BATTLE": "Battle", "BLADE": "Blade",
    "BOBA": "Boba", "BOOMADIER": "Boomadier", "CAPITAL": "Capital", "CAPTAIN": "Captain",
    "CHEWBACCA": "Chewbacca", "CLONE": "Clone", "COMMANDER": "Commander", "CORUSCANT": "Coruscant",
    "DARK": "Dark", "DARTH": "Darth", "DEATH": "Death", "DROID": "Droid", "EMPEROR": "Emperor",
    "EXECUTOR": "Executor", "FINALIZER": "Finalizer", "FIRST": "First", "FLEET": "Fleet", "GENERAL": "General",
    "GEONOSIAN": "Geonosian", "GRAND": "Grand", "GREAT": "Great", "GUARD": "Guard", "HOTH": "Hoth",
    "HUNTER": "Hunter", "IMPERIAL": "Imperial", "JEDI": "Jedi", "KENOBI": "Kenobi", "KNIGHT": "Knight",
    "LANDO": "Lando", "LEIA": "Leia", "LUKE": "Luke", "MANDALORIAN": "Mandalorian", "MASTER": "Master",
    "MILLENNIUM": "Millennium", "MOFF": "Moff", "NIGHTSISTER": "Nightsister", "ORDER": "Order",
    "PALPATINE": "Palpatine", "PILOT": "Pilot", "PRINCESS": "Princess", "REBEL": "Rebel", "REY": "Rey",
    "SCION": "Scion", "SCOUT": "Scout", "SHUTTLE": "Shuttle", "SISTER": "Sister", "SITH": "Sith",
    "SKYWALKER": "Skywalker", "SOLDIER": "Soldier", "SPECIAL": "Special", "STAR": "Star", "STARFIGHTER": "Starfighter",
    "STORMTROOPER": "Stormtrooper", "SUPER": "Super", "SUPREME": "Supreme", "TANO": "Tano", "TIE": "TIE",
    "TROOPER": "Trooper", "UNDERCOVER": "Undercover", "UNDERWORLD": "Underworld", "UNMASKED": "Unmasked",
    "VADER": "Vader", "WARS": "Wars", "WING": "Wing", "WOOKIEE": "Wookiee", "YODA": "Yoda",
}
ROLE_OVERRIDES = {
    "Grand Moff Tarkin": ("debuffer", "Speed / Potency", "Speed", "Protection / Critical Damage", "Potency", ["speed", "potency", "survival"]),
    "Appo": ("raid attacker/support", "Speed / Critical Damage / Offense", "Speed", "Critical Damage", "Offense", ["speed", "offense", "crit"]),
    "Scorch": ("tank", "Speed / Health / Defense", "Speed / Protection", "Health / Protection", "Protection / Tenacity", ["speed", "survival", "tenacity"]),
    "Disguised Clone Trooper": ("debuffer/attacker", "Speed / Offense / Potency", "Speed", "Health / Critical Damage", "Potency / Offense", ["speed", "potency", "offense"]),
    "CX-2": ("support/tank", "Speed / Health / Protection", "Speed", "Health / Protection", "Protection / Health", ["speed", "survival"]),
    "Kelleran Beq": ("support", "Speed / Health", "Speed", "Health / Protection", "Health / Protection", ["speed", "survival"]),
    "Temple Guard": ("tank", "Speed / Health", "Speed / Protection", "Health", "Protection", ["speed", "survival"]),
    "Depa Billaba": ("attacker/support", "Speed / Critical Damage / Offense", "Speed", "Critical Damage", "Offense", ["speed", "offense", "crit"]),
    "Shaak Ti": ("support", "Speed / Health", "Speed", "Health / Protection", "Health / Protection", ["speed", "survival"]),
    "Plo Koon": ("support/debuffer", "Speed / Potency / Health", "Speed", "Protection / Health", "Potency / Protection", ["speed", "potency", "survival"]),
    "Sana Starros": ("support", "Speed / Potency / Health", "Speed", "Health / Protection", "Potency / Health", ["speed", "potency", "survival"]),
    "Hondo Ohnaka": ("control/support", "Speed / Health / Protection", "Speed", "Health", "Protection / Potency", ["speed", "survival", "potency"]),
    "Enfys Nest": ("survival/solo", "Speed / Critical Damage / Tenacity", "Speed", "Critical Damage / Health", "Tenacity / Protection", ["speed", "tenacity", "survival", "offense"]),
    "Supreme Leader Kylo Ren": ("GL attacker", "Speed / Health / Offense", "Speed", "Critical Damage / Health", "Offense / Health", ["speed", "offense", "crit", "survival"]),
    "Jabba the Hutt": ("GL support/tank", "Speed / Health", "Speed", "Health", "Health", ["speed", "survival"]),
    "Jedi Master Luke Skywalker": ("GL tank", "Speed / Health / Protection", "Speed", "Protection / Health", "Protection / Health", ["speed", "survival"]),
    "Leia Organa": ("GL attacker/support", "Speed / Offense / Health", "Speed", "Critical Damage / Health", "Offense / Health", ["speed", "offense", "crit", "survival"]),
    "Commander Luke Skywalker": ("attacker", "Speed / Critical Damage / Offense", "Speed", "Critical Damage", "Offense", ["speed", "offense", "crit"]),
    "Darth Vader": ("attacker/debuffer", "Speed / Critical Damage / Offense", "Speed", "Critical Damage", "Offense / Potency", ["speed", "offense", "crit", "potency"]),
    "Emperor Palpatine": ("debuffer/support", "Speed / Potency", "Speed", "Protection / Health", "Potency / Protection", ["speed", "potency", "survival"]),
    "Admiral Piett": ("support", "Speed / Defense / Health", "Speed", "Health / Defense", "Defense / Protection", ["speed", "survival"]),
    "Darth Revan": ("attacker/debuffer", "Speed / Offense / Critical Damage", "Speed", "Critical Damage / Offense", "Offense", ["speed", "offense", "crit", "potency"]),
    "Darth Malak": ("tank", "Speed / Health / Protection", "Speed / Protection", "Protection / Health", "Tenacity / Protection", ["speed", "survival", "tenacity"]),
    "General Skywalker": ("attacker/tank", "Speed / Protection / Offense", "Speed", "Protection / Offense", "Protection / Offense", ["speed", "survival", "offense"]),
    "Bossk": ("tank", "Speed / Protection / Health", "Speed", "Protection", "Protection", ["speed", "survival", "tenacity"]),
    "Fennec Shand": ("attacker", "Speed / Critical Damage / Offense", "Speed", "Critical Damage / Offense", "Offense", ["speed", "offense", "crit"]),
}

SLOT_MAP = {"1": "square", "2": "arrow", "3": "diamond", "4": "triangle", "5": "circle", "6": "cross", "receiver": "arrow", "holoarray": "triangle", "databus": "circle", "multiplexer": "cross"}
SET_MAP = {"1": "Health", "2": "Offense", "3": "Defense", "4": "Speed", "5": "Critical Chance", "6": "Critical Damage", "7": "Potency", "8": "Tenacity"}
STAT_ID_MAP = {"1": "Health", "5": "Speed", "6": "Flat Offense", "7": "Flat Offense", "14": "Critical Chance", "15": "Critical Chance", "16": "Critical Damage", "17": "Potency", "18": "Tenacity", "28": "Protection", "41": "Flat Offense", "42": "Defense", "45": "Critical Chance", "48": "Offense %", "49": "Defense %", "53": "Critical Chance", "55": "Health %", "56": "Protection %"}

SUMMARY_COLS = ["character_name", "gear/relic_level", "priority_tier", "current_mod_score", "expected_role", "recommended_sets", "recommended_primary_arrow", "recommended_primary_triangle", "recommended_primary_cross", "main_issue", "action_recommendation"]
DETAIL_COLS = ["character_name", "slot", "set", "rarity/dots", "level", "primary_stat", "secondary_speed", "secondary_offense_percent", "secondary_health_percent", "secondary_protection_percent", "secondary_potency", "secondary_tenacity", "secondary_crit_chance", "secondary_flat_offense", "speed_rolls_estimate", "mod_quality_score", "keep_or_move", "recommended_target_if_move"]
GOOD_COLS = ["current_character", "slot", "set", "primary", "important_secondaries", "mod_quality_score", "why_it_is_good", "suggested_target_character", "priority"]
BAD_COLS = ["character_name", "priority_tier", "slot", "current_mod_problem", "suggested_replacement_type", "urgency"]
SWAP_COLS = ["move_priority", "source_character", "source_slot", "target_character", "target_slot", "reason", "expected_gain", "risk_or_note"]

@dataclass
class FetchResult:
    payload: Any | None
    source: str
    errors: list[str] = field(default_factory=list)
    extraction_date: str = field(default_factory=lambda: datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"))

@dataclass
class ModRecord:
    character_name: str
    slot: str = "unknown"
    set_name: str = "unknown"
    rarity_dots: str = ""
    dots: float = 0.0
    level: int = 0
    primary_stat: str = ""
    secondaries: dict[str, float] = field(default_factory=dict)
    speed_rolls_estimate: int = 0
    mod_quality_score: float = 0.0
    keep_or_move: str = "keep"
    recommended_target_if_move: str = ""

@dataclass
class CharacterRecord:
    name: str
    base_id: str = ""
    gear: Any = ""
    relic_level: Any = ""
    mods: list[ModRecord] = field(default_factory=list)
    priority_tier: str = "Secondary"
    expected_role: str = "unknown"
    recommended_sets: str = ""
    recommended_primary_arrow: str = ""
    recommended_primary_triangle: str = ""
    recommended_primary_cross: str = ""
    current_mod_score: float = 0.0
    main_issue: str = ""
    action_recommendation: str = ""


def norm_key(value: Any) -> str:
    text = "" if value is None else str(value)
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", "", text.lower())


def clean(value: Any) -> str:
    return re.sub(r"\s+", " ", "" if value is None else str(value)).strip()


def num(value: Any) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    m = re.search(r"[-+]?\d+(?:[\.,]\d+)?", str(value))
    return float(m.group(0).replace(",", ".")) if m else 0.0


def first(data: dict[str, Any], keys: Iterable[str], default: Any = "") -> Any:
    if not isinstance(data, dict):
        return default
    index = {norm_key(k): k for k in data}
    for key in keys:
        actual = index.get(norm_key(key))
        if actual is not None and data.get(actual) not in (None, ""):
            return data[actual]
    return default


def canonical_name(name: str, base_id: str = "") -> str:
    for candidate in [norm_key(name), norm_key(base_id)]:
        if candidate in ALIASES:
            return ALIASES[candidate]
    for wanted in PRIORITY_1 + PRIORITY_2:
        wk = norm_key(wanted)
        if any(c == wk or wk in c or c in wk for c in [norm_key(name), norm_key(base_id)] if c):
            return wanted
    return name


def canonical_slot(value: Any) -> str:
    if isinstance(value, dict):
        value = first(value, ["name", "id", "slot", "slotId"])
    key = norm_key(value)
    return SLOT_MAP.get(key, key if key in {"square", "arrow", "diamond", "triangle", "circle", "cross"} else clean(value).lower() or "unknown")


def canonical_set(value: Any) -> str:
    if isinstance(value, dict):
        value = first(value, ["name", "id", "set", "setId"])
    key = norm_key(value)
    if key in SET_MAP:
        return SET_MAP[key]
    for label in SET_MAP.values():
        if norm_key(label) in key:
            return label
    return clean(value) or "unknown"


def canonical_stat(value: Any) -> str:
    if isinstance(value, dict):
        value = first(value, ["name", "statName", "unitStatName", "unitStat", "stat", "id", "unitStatId", "statId"])
    raw = clean(value)
    key = norm_key(raw)
    if key in STAT_ID_MAP:
        return STAT_ID_MAP[key]
    if "speed" in key: return "Speed"
    if "criticaldamage" in key or key in {"critdamage", "cd"}: return "Critical Damage"
    if "criticalchance" in key or "critchance" in key or key == "cc": return "Critical Chance"
    if "offense" in key or "damage" in key:
        return "Offense %" if "%" in raw or "percent" in key or "pct" in key else "Flat Offense"
    if "health" in key: return "Health %" if "%" in raw or "percent" in key or "pct" in key else "Health"
    if "protection" in key: return "Protection %" if "%" in raw or "percent" in key or "pct" in key else "Protection"
    if "defense" in key or "armor" in key or "resistance" in key: return "Defense %" if "%" in raw or "percent" in key or "pct" in key else "Defense"
    if "potency" in key: return "Potency"
    if "tenacity" in key: return "Tenacity"
    if "accuracy" in key: return "Accuracy"
    if "avoidance" in key: return "Critical Avoidance"
    return raw


def stat_key(stat: Any) -> str:
    name = canonical_stat(stat)
    key = norm_key(name)
    if "%" in name:
        if "offense" in key: return "offense_percent"
        if "health" in key: return "health_percent"
        if "protection" in key: return "protection_percent"
        if "defense" in key: return "defense_percent"
    return {
        "speed": "speed", "offensepercent": "offense_percent", "flatoffense": "flat_offense",
        "healthpercent": "health_percent", "protectionpercent": "protection_percent",
        "defensepercent": "defense_percent", "potency": "potency", "tenacity": "tenacity",
        "criticalchance": "crit_chance", "criticaldamage": "crit_damage",
        "health": "flat_health", "protection": "flat_protection", "defense": "flat_defense",
    }.get(key, key)


def stat_value(stat: str, value: Any) -> float:
    x = num(value)
    if x == 0:
        return 0.0
    if "%" in str(value):
        return round(x, 2)
    if abs(x) >= 100_000_000:
        x /= 100_000_000
    elif abs(x) >= 1_000_000:
        x /= 1_000_000
    elif stat_key(stat).endswith("percent") and abs(x) > 100:
        x /= 100
    return round(x, 2)


def comlink_stat_value(stat_obj: dict[str, Any]) -> float:
    stat_id = int(num(first(stat_obj, ["unitStatId", "statId", "id"], 0)))
    stat_decimal = num(first(stat_obj, ["statValueDecimal"], 0))
    unscaled = num(first(stat_obj, ["unscaledDecimalValue"], 0))
    if stat_id in {5, 1, 28, 41, 42} and unscaled:
        return round(unscaled / 100_000_000, 2)
    if stat_id in {16, 17, 18, 45, 48, 49, 53, 54, 55, 56} and stat_decimal:
        return round(stat_decimal / 100, 2)
    if unscaled:
        return round(unscaled / 100_000_000, 2)
    return stat_value(canonical_stat(stat_id), stat_decimal)


def parse_stat(obj: Any) -> tuple[str, float, int | None]:
    if obj is None:
        return "", 0.0, None
    if isinstance(obj, list) and len(obj) >= 2:
        name = canonical_stat(obj[0])
        return name, stat_value(name, obj[1]), None
    if isinstance(obj, str):
        name = canonical_stat(obj)
        return name, stat_value(name, obj), None
    if not isinstance(obj, dict):
        return canonical_stat(obj), 0.0, None
    if first(obj, ["unitStatId", "statId"], None) not in (None, ""):
        name = canonical_stat(first(obj, ["unitStatId", "statId"]))
        rolls = first(obj, ["rolls", "statRolls", "rollCount"], None)
        return name, comlink_stat_value(obj), int(num(rolls)) if rolls not in (None, "") else None
    nested = first(obj, ["stat", "unitStat"], None)
    if isinstance(nested, dict):
        name, value, nested_rolls = parse_stat(nested)
    else:
        name = canonical_stat(first(obj, ["name", "statName", "unitStatName", "unitStat", "stat", "id", "unitStatId", "statId"]))
        value, nested_rolls = 0.0, None
    explicit_value = first(obj, ["value", "statValue", "statValueDecimal", "displayValue", "rollValue", "amount"], None)
    rolls = first(obj, ["rolls", "statRolls", "rollCount"], nested_rolls)
    if explicit_value not in (None, ""):
        value = stat_value(name, explicit_value)
    return name, value, int(num(rolls)) if rolls not in (None, "") else None


def speed_rolls(speed: float) -> int:
    return 0 if speed <= 0 else max(1, min(6, int(round(speed / 4.2))))


def load_json(path: Path) -> Any:
    with path.open("r", encoding="utf-8-sig") as handle:
        return json.load(handle)


def load_local_export(export_dir: Path) -> Any | None:
    if not export_dir.exists():
        return None
    for name in ["player.json", "roster.json", "mods.json", "swgoh_export.json"]:
        path = export_dir / name
        if path.exists():
            return load_json(path)
    json_files = sorted(export_dir.glob("*.json"))
    if json_files:
        return load_json(json_files[0])
    chars_csv, mods_csv = export_dir / "characters.csv", export_dir / "mods.csv"
    if chars_csv.exists() or mods_csv.exists():
        return {
            "characters": pd.read_csv(chars_csv).fillna("").to_dict("records") if chars_csv.exists() else [],
            "mods": pd.read_csv(mods_csv).fillna("").to_dict("records") if mods_csv.exists() else [],
        }
    return None


def fetch_roster_data(
    ally_code: str = ALLY_CODE_DEFAULT,
    comlink_url: str | None = None,
    input_json: Path | None = None,
    export_dir: Path = DEFAULT_EXPORT_DIR,
    no_network: bool = False,
) -> FetchResult:
    errors: list[str] = []
    if input_json:
        try:
            return FetchResult(load_json(input_json), f"local_json:{input_json}", errors)
        except Exception as exc:
            errors.append(f"local_json failed: {exc}")
    local = load_local_export(export_dir)
    if local is not None:
        return FetchResult(local, f"local_export:{export_dir}", errors)
    if no_network:
        errors.append("network disabled and no local export found")
        return FetchResult(None, "no_data", errors)

    comlink_url = comlink_url or os.getenv("SWGOH_COMLINK_URL") or "http://localhost:3000"
    payload = try_comlink_python(ally_code, comlink_url, errors)
    if payload is not None:
        return FetchResult(payload, f"swgoh-comlink python:{comlink_url}", errors)
    payload = try_comlink_rest(ally_code, comlink_url, errors)
    if payload is not None:
        return FetchResult(payload, f"swgoh-comlink rest:{comlink_url}", errors)
    payload = try_swgohgg_api(ally_code, errors)
    if payload is not None:
        return FetchResult(payload, "swgoh.gg public api", errors)
    payload = try_swgohgg_pages(ally_code, errors)
    if payload is not None:
        return FetchResult(payload, "swgoh.gg public pages", errors)
    errors.append("all automated sources failed; place player.json or mods.csv in data_exports")
    return FetchResult(None, "no_data", errors)


def try_comlink_python(ally_code: str, url: str, errors: list[str]) -> Any | None:
    try:
        from swgoh_comlink import SwgohComlink  # type: ignore
    except Exception as exc:
        errors.append(f"comlink-python unavailable: {exc}")
        return None
    try:
        return SwgohComlink(url=url).get_player(allycode=int(ally_code))
    except Exception as exc:
        errors.append(f"comlink-python get_player failed: {exc}")
        return None


def try_comlink_rest(ally_code: str, url: str, errors: list[str]) -> Any | None:
    endpoint = f"{url.rstrip('/')}/player"
    for body in [{"allyCode": int(ally_code), "enums": False}, {"allycode": int(ally_code), "enums": False}]:
        try:
            response = requests.post(endpoint, json=body, timeout=12)
            if response.ok:
                data = response.json()
                if data:
                    return data
            errors.append(f"comlink rest returned {response.status_code}")
        except Exception as exc:
            errors.append(f"comlink rest failed: {exc}")
            return None
    return None


def try_swgohgg_api(ally_code: str, errors: list[str]) -> Any | None:
    urls = [
        f"https://swgoh.gg/api/player/{ally_code}/",
        f"https://swgoh.gg/api/players/{ally_code}/",
        f"https://swgoh.gg/api/player/{ally_code}/characters/",
        f"https://swgoh.gg/api/player/{ally_code}/mods/",
    ]
    collected: dict[str, Any] = {}
    for url in urls:
        try:
            response = requests.get(url, timeout=15, headers=HTTP_HEADERS)
            if response.ok and "json" in response.headers.get("content-type", ""):
                data = response.json()
                key = url.rstrip("/").split("/")[-1]
                if key in {"characters", "mods"}:
                    collected[key] = data
                else:
                    return data
            else:
                errors.append(f"swgoh.gg api {url} returned {response.status_code}")
        except Exception as exc:
            errors.append(f"swgoh.gg api {url} failed: {exc}")
    return collected or None


def try_swgohgg_pages(ally_code: str, errors: list[str]) -> Any | None:
    pages = [f"https://swgoh.gg/p/{ally_code}/", f"https://swgoh.gg/p/{ally_code}/characters/", f"https://swgoh.gg/p/{ally_code}/mods/"]
    candidates: list[Any] = []
    for url in pages:
        try:
            response = requests.get(url, timeout=15, headers=HTTP_HEADERS)
            if not response.ok:
                errors.append(f"swgoh.gg page {url} returned {response.status_code}")
                continue
            candidates.extend(extract_json_from_html(response.text))
        except Exception as exc:
            errors.append(f"swgoh.gg page {url} failed: {exc}")
    for candidate in candidates:
        text = json.dumps(candidate, default=str).lower()[:200000]
        if any(token in text for token in ["rosterunit", "equippedstatmod", "allycode", "mods"]):
            return candidate
    return {"html_json_candidates": candidates} if candidates else None


def extract_json_from_html(html: str) -> list[Any]:
    soup = BeautifulSoup(html, "html.parser")
    out: list[Any] = []
    for script in soup.find_all("script"):
        text = (script.string or script.get_text() or "").strip()
        if not text:
            continue
        if script.get("type") == "application/json" or script.get("id") == "__NEXT_DATA__":
            try:
                out.append(json.loads(text))
            except Exception:
                pass
    return out


def fetch_character_metadata(no_network: bool = False) -> dict[str, str]:
    mapping: dict[str, str] = {norm_key(k): v for k, v in BASE_ID_TO_NAME.items()}
    if no_network:
        return mapping
    try:
        response = requests.get(CHARACTER_API_URL, timeout=15, headers=HTTP_HEADERS)
        if not response.ok:
            return mapping
        data = response.json()
    except Exception:
        return mapping
    rows = data if isinstance(data, list) else data.get("data", []) if isinstance(data, dict) else []
    for row in rows:
        if not isinstance(row, dict):
            continue
        name = clean(first(row, ["name", "character_name"]))
        base = clean(first(row, ["base_id", "baseId", "defId", "id"]))
        if name:
            mapping[norm_key(name)] = name
        if name and base:
            mapping[norm_key(base)] = name
    return mapping


def load_local_mod_meta_report(export_dir: Path) -> tuple[dict[str, dict[str, str]], str] | None:
    for filename in ["mod_meta_report.csv", "swgohgg_mod_meta_report.csv"]:
        path = export_dir / filename
        if not path.exists():
            continue
        frame = pd.read_csv(path).fillna("")
        columns = list(frame.columns)
        char_col = next((c for c in columns if any(x in norm_key(c) for x in ["character", "unit", "name"])), None)
        set_col = next((c for c in columns if "set" in norm_key(c)), None)
        arrow_col = next((c for c in columns if any(x in norm_key(c) for x in ["receiver", "arrow"])), None)
        triangle_col = next((c for c in columns if any(x in norm_key(c) for x in ["holo", "triangle"])), None)
        cross_col = next((c for c in columns if any(x in norm_key(c) for x in ["multiplexer", "cross"])), None)
        if not char_col:
            return {}, f"local_csv:{path} ignored (no character/name column found)"
        parsed: dict[str, dict[str, str]] = {}
        for _, row in frame.iterrows():
            name = clean(row.get(char_col, ""))
            if not name:
                continue
            parsed[norm_key(name)] = {
                "sets": clean(row.get(set_col, "")) if set_col else "",
                "arrow": clean(row.get(arrow_col, "")) if arrow_col else "",
                "triangle": clean(row.get(triangle_col, "")) if triangle_col else "",
                "cross": clean(row.get(cross_col, "")) if cross_col else "",
            }
        return parsed, f"local_csv:{path}"
    return None


def fetch_mod_meta_report(no_network: bool = False, export_dir: Path = DEFAULT_EXPORT_DIR) -> tuple[dict[str, dict[str, str]], str]:
    local = load_local_mod_meta_report(export_dir)
    if local is not None:
        return local
    fallback_note = "using local ROLE_OVERRIDES/default role rules"
    if no_network:
        return {}, f"not fetched (network disabled); {fallback_note}"
    try:
        response = requests.get(MOD_META_URL, timeout=20, headers=HTTP_HEADERS)
        response.raise_for_status()
        data = parse_mod_meta_html(response.text)
        return data, MOD_META_URL if data else f"swgoh.gg fetched but no table parsed; {fallback_note}"
    except Exception as exc:
        return {}, f"not fetched ({exc}); {fallback_note}"


def parse_mod_meta_html(html: str) -> dict[str, dict[str, str]]:
    result: dict[str, dict[str, str]] = {}
    try:
        tables = pd.read_html(StringIO(html))
    except Exception:
        tables = []
    for table in tables:
        table.columns = [" ".join(clean(x) for x in col if clean(x)) if isinstance(col, tuple) else clean(col) for col in table.columns]
        cols = list(table.columns)
        char_col = next((c for c in cols if "character" in norm_key(c)), None)
        if not char_col:
            continue
        set_col = next((c for c in cols if "set" in norm_key(c)), None)
        arrow_col = next((c for c in cols if any(x in norm_key(c) for x in ["receiver", "arrow"])), None)
        triangle_col = next((c for c in cols if any(x in norm_key(c) for x in ["holo", "triangle"])), None)
        cross_col = next((c for c in cols if any(x in norm_key(c) for x in ["multiplexer", "cross"])), None)
        for _, row in table.iterrows():
            name = clean(row.get(char_col, ""))
            if not name or name.lower() == "nan":
                continue
            values = [clean(v) for v in row.tolist() if clean(v) and clean(v).lower() != "nan"]
            rec = {
                "sets": clean(row.get(set_col, "")) if set_col else (values[1] if len(values) > 1 else ""),
                "arrow": clean(row.get(arrow_col, "")) if arrow_col else "",
                "triangle": clean(row.get(triangle_col, "")) if triangle_col else "",
                "cross": clean(row.get(cross_col, "")) if cross_col else "",
            }
            if (not rec["arrow"] or not rec["cross"]) and len(values) >= 5:
                rec.update({"sets": values[1], "arrow": values[2], "triangle": values[3], "cross": values[-1]})
            result[norm_key(name)] = rec
    return result


def find_list(obj: Any, keys: Iterable[str]) -> list[Any] | None:
    wanted = {norm_key(k) for k in keys}
    if isinstance(obj, dict):
        for key, value in obj.items():
            if norm_key(key) in wanted and isinstance(value, list):
                return value
        for value in obj.values():
            found = find_list(value, keys)
            if found is not None:
                return found
    elif isinstance(obj, list):
        for item in obj:
            found = find_list(item, keys)
            if found is not None:
                return found
    return None


def fetch_mod_data(fetch_result: FetchResult, character_metadata: dict[str, str] | None = None) -> list[CharacterRecord]:
    return normalize_player_payload(fetch_result.payload, character_metadata or {})


def normalize_player_payload(payload: Any, metadata: dict[str, str]) -> list[CharacterRecord]:
    if payload is None:
        return []
    roster = find_list(payload, ["rosterUnit", "rosterUnits", "roster", "units", "characters"])
    characters: list[CharacterRecord] = []
    if roster:
        characters = [parse_character(row, metadata) for row in roster if isinstance(row, dict)]

    flat_mods = []
    if isinstance(payload, dict):
        candidate = first(payload, ["mods", "mod_detail", "modDetail"], [])
        if isinstance(candidate, list):
            flat_mods = candidate
    if flat_mods:
        by_name = {norm_key(c.name): c for c in characters}
        for raw in flat_mods:
            if not isinstance(raw, dict):
                continue
            name = clean(first(raw, ["character_name", "current_character", "character", "unit", "unit_name"]))
            base = clean(first(raw, ["base_id", "baseId", "defId", "unitDefId"]))
            if not name:
                name = metadata.get(norm_key(base), humanize_base_id(base))
            mod = parse_mod(raw, name)
            key = norm_key(name)
            if key not in by_name:
                by_name[key] = CharacterRecord(name=name, base_id=base)
                characters.append(by_name[key])
            by_name[key].mods.append(mod)
    return characters



def split_definition_id(value: Any) -> str:
    text = clean(value)
    return text.split(":", 1)[0] if text else ""

def humanize_base_id(base_id: Any) -> str:
    raw = split_definition_id(base_id).strip()
    if not raw:
        return "Unknown"

    key = raw.upper()
    if key in DISPLAY_NAME_OVERRIDES:
        return DISPLAY_NAME_OVERRIDES[key]

    key = re.sub(r"_S\d+$", "", key)
    key = re.sub(r"_(GLE|GLEVENT|GLE_INHERIT|SPEEDERBIKERAID|EVENT|LEGENDARY).*$", "", key)
    if key in DISPLAY_NAME_OVERRIDES:
        return DISPLAY_NAME_OVERRIDES[key]

    normalized = key.replace("_", "")
    words: list[str] = []
    word_keys = sorted(DISPLAY_WORDS, key=len, reverse=True)
    i = 0
    while i < len(normalized):
        if normalized[i].isdigit():
            j = i
            while j < len(normalized) and normalized[j].isdigit():
                j += 1
            words.append(normalized[i:j])
            i = j
            continue

        matched = None
        for token in word_keys:
            if normalized.startswith(token, i):
                matched = token
                break
        if matched:
            words.append(DISPLAY_WORDS[matched])
            i += len(matched)
            continue

        j = i + 1
        while j < len(normalized) and not any(normalized.startswith(token, j) for token in word_keys):
            j += 1
        chunk = normalized[i:j]
        words.append(chunk[:1] + chunk[1:].lower())
        i = j

    return " ".join(words).replace("  ", " ").strip() or raw
def parse_character(row: dict[str, Any], metadata: dict[str, str]) -> CharacterRecord:
    data = row.get("data") if isinstance(row.get("data"), dict) else row
    raw_base = first(data, ["defId", "baseId", "base_id", "definitionId", "unitDefId", "id"])
    base = split_definition_id(raw_base)
    name = clean(first(data, ["name", "character_name", "unitName"])) or metadata.get(norm_key(base), humanize_base_id(base))
    gear = first(data, ["gear", "gearLevel", "gear_level", "currentTier"])
    relic_raw = first(data, ["relic", "relicLevel", "relic_level"])
    relic = parse_relic(relic_raw)
    mods_raw = find_list(row, ["equippedStatMod", "equippedStatMods", "equipped_mods", "statMods", "mods"]) or []
    mods = [parse_mod(m, name) for m in mods_raw if isinstance(m, dict)]
    return CharacterRecord(name=name, base_id=base, gear=gear, relic_level=relic, mods=mods)


def parse_relic(value: Any) -> Any:
    if isinstance(value, dict):
        if first(value, ["currentTier"], None) not in (None, ""):
            return max(0, int(num(first(value, ["currentTier"])) - 2))
        value = first(value, ["level", "relicLevel", "tier"])
    x = num(value)
    return int(x) if x else ""


def parse_mod(raw: dict[str, Any], char_name: str) -> ModRecord:
    mod_def = clean(first(raw, ["definitionId", "definition_id", "modDefinitionId"], ""))
    if len(mod_def) >= 3 and mod_def[:3].isdigit():
        set_name = SET_MAP.get(mod_def[0], "unknown")
        dots_raw = mod_def[1]
        slot = canonical_slot(mod_def[2])
    else:
        slot = canonical_slot(first(raw, ["slot", "slotName", "slot_id", "slotId", "modSlot"], "unknown"))
        set_name = canonical_set(first(raw, ["set", "setName", "set_name", "setId", "setDefinitionId", "bonusType"], "unknown"))
        dots_raw = first(raw, ["dots", "pips", "rarity", "tier"], "")
    level = int(num(first(raw, ["level", "modLevel"], 0)))
    primary_name, _, _ = parse_stat(first(raw, ["primaryStat", "primary", "primary_stat", "primaryStatValue"], None))
    if not primary_name:
        primary_name = canonical_stat(first(raw, ["primary_stat", "primaryStatName", "primary_name"]))

    secondaries: dict[str, float] = {}
    speed_roll_count = None
    sec_list = first(raw, ["secondaryStat", "secondaryStats", "secondaries", "secondary_stats"], [])
    if isinstance(sec_list, dict):
        sec_list = list(sec_list.values())
    if isinstance(sec_list, list):
        for item in sec_list:
            name, value, rolls = parse_stat(item)
            key = stat_key(name)
            if key:
                secondaries[key] = secondaries.get(key, 0.0) + value
            if key == "speed" and rolls is not None:
                speed_roll_count = rolls

    flat = {
        "secondary_speed": "speed", "speed": "speed",
        "secondary_offense_percent": "offense_percent", "offense_percent": "offense_percent",
        "secondary_health_percent": "health_percent", "health_percent": "health_percent",
        "secondary_protection_percent": "protection_percent", "protection_percent": "protection_percent",
        "secondary_potency": "potency", "potency": "potency",
        "secondary_tenacity": "tenacity", "tenacity": "tenacity",
        "secondary_crit_chance": "crit_chance", "crit_chance": "crit_chance",
        "secondary_flat_offense": "flat_offense", "flat_offense": "flat_offense",
    }
    raw_index = {norm_key(k): k for k in raw}
    for col, key in flat.items():
        actual = raw_index.get(norm_key(col))
        if actual is not None and raw.get(actual) not in (None, ""):
            secondaries[key] = stat_value(key, raw[actual])
    spd = secondaries.get("speed", 0.0)
    return ModRecord(char_name, slot, set_name, clean(dots_raw), num(dots_raw), level, primary_name, secondaries, int(speed_roll_count) if speed_roll_count is not None else speed_rolls(spd))


def classify_character_priority(character: CharacterRecord | str) -> str:
    if isinstance(character, CharacterRecord):
        name, base, relic = character.name, character.base_id, num(character.relic_level)
    else:
        name, base, relic = str(character), "", 0
    canonical = canonical_name(name, base)
    if canonical in PRIORITY_1:
        return "P1 Raid Order 66"
    if canonical in PRIORITY_2:
        return "P2 core account"
    if relic >= 1:
        return "P3 relic secondary"
    return "Secondary"


def infer_role(name: str) -> str:
    k = norm_key(name)
    if any(x in k for x in ["guard", "bossk", "malak", "kenobi"]):
        return "tank"
    if any(x in k for x in ["tarkin", "palpatine", "thrawn"]):
        return "debuffer/support"
    if any(x in k for x in ["vader", "luke", "revan", "trooper", "shand", "ren"]):
        return "attacker"
    return "support"


def default_wants(role: str) -> list[str]:
    k = norm_key(role)
    wants = ["speed"]
    if "attacker" in k:
        wants += ["offense", "crit"]
    if "debuffer" in k or "control" in k:
        wants.append("potency")
    if "tank" in k or "support" in k or "gl" in k:
        wants.append("survival")
    if "solo" in k:
        wants.append("tenacity")
    return wants


def default_recs(role: str) -> tuple[str, str, str, str]:
    k = norm_key(role)
    if "attacker" in k:
        return "Speed / Offense / Critical Damage", "Speed", "Critical Damage / Offense", "Offense / Potency"
    if "tank" in k:
        return "Speed / Health / Protection / Defense", "Speed / Protection", "Health / Protection", "Protection / Health / Tenacity"
    if "debuffer" in k or "control" in k:
        return "Speed / Potency", "Speed", "Health / Protection", "Potency / Protection"
    return "Speed / Health", "Speed", "Health / Protection", "Health / Protection"


def recommendations_for_character(character: CharacterRecord, meta: dict[str, dict[str, str]]) -> tuple[str, str, str, str, str, list[str]]:
    canonical = canonical_name(character.name, character.base_id)
    role, sets, arrow, triangle, cross, wants = ROLE_OVERRIDES.get(canonical, (infer_role(character.name), "", "", "", "", []))
    dsets, darrow, dtri, dcross = default_recs(role)
    meta_row = meta.get(norm_key(character.name)) or meta.get(norm_key(canonical)) or {}
    return (
        role,
        meta_row.get("sets") or sets or dsets,
        meta_row.get("arrow") or arrow or darrow,
        meta_row.get("triangle") or triangle or dtri,
        meta_row.get("cross") or cross or dcross,
        wants or default_wants(role),
    )


def primary_matches(primary: str, recommended: str) -> bool:
    if not primary or not recommended:
        return True
    p, r = norm_key(primary), norm_key(recommended)
    if p in r:
        return True
    aliases = {"offensepercent": "offense", "healthpercent": "health", "protectionpercent": "protection", "criticaldamage": "critdamage", "criticalchance": "critchance"}
    return aliases.get(p, p) in r


def score_mod(mod: ModRecord, expected_role: str = "", wants: list[str] | None = None) -> float:
    wants = wants or default_wants(expected_role)
    s = mod.secondaries.get("speed", 0.0)
    off = mod.secondaries.get("offense_percent", 0.0)
    flat_off = mod.secondaries.get("flat_offense", 0.0)
    hp = mod.secondaries.get("health_percent", 0.0)
    prot = mod.secondaries.get("protection_percent", 0.0)
    defense = mod.secondaries.get("defense_percent", 0.0)
    potency = mod.secondaries.get("potency", 0.0)
    tenacity = mod.secondaries.get("tenacity", 0.0)
    cc = mod.secondaries.get("crit_chance", 0.0)

    score = 0.0
    score += 8 if mod.dots >= 6 else 5 if mod.dots >= 5 else 0
    score += 6 if mod.level >= 15 else max(0, mod.level / 15 * 4)
    score += min(34, s * 1.35)
    score += 12 if s >= 25 else 9 if s >= 20 else 5 if s >= 15 else 0
    score += min(14, off * 2.2) + (min(8, flat_off / 35) if flat_off else 0)
    score += min(12, cc * 1.6)
    score += min(10, (hp + prot) * 1.2) + min(6, defense)
    score += min(9, potency * 1.2) + min(8, tenacity)

    pk = stat_key(mod.primary_stat)
    if mod.slot == "arrow" and pk == "speed":
        score += 10
    if "offense" in wants and mod.slot in {"triangle", "cross"} and pk in {"offense_percent", "flat_offense", "crit_damage", "crit_chance"}:
        score += 10
    if "potency" in wants and mod.slot == "cross" and pk == "potency":
        score += 10
    if "survival" in wants and pk in {"health_percent", "protection_percent", "defense_percent", "flat_health", "flat_protection"}:
        score += 7
    if "tenacity" in wants and mod.slot == "cross" and pk == "tenacity":
        score += 8
    if mod.dots and mod.dots < 5:
        score -= 10
    if mod.level and mod.level < 12:
        score -= 6
    return round(max(0, min(100, score)), 1)


def score_character_modding(character: CharacterRecord, meta_report: dict[str, dict[str, str]] | None = None) -> CharacterRecord:
    meta_report = meta_report or {}
    character.priority_tier = classify_character_priority(character)
    role, sets, arrow, triangle, cross, wants = recommendations_for_character(character, meta_report)
    character.expected_role = role
    character.recommended_sets = sets
    character.recommended_primary_arrow = arrow
    character.recommended_primary_triangle = triangle
    character.recommended_primary_cross = cross
    if not character.mods:
        character.current_mod_score = 0.0
        character.main_issue = "No equipped mods found in available data"
        character.action_recommendation = "Import equipped mods or verify public profile visibility"
        return character
    for mod in character.mods:
        mod.mod_quality_score = score_mod(mod, role, wants)
    avg = sum(m.mod_quality_score for m in character.mods) / max(1, len(character.mods))
    coverage = min(100, len(character.mods) / 6 * 100)
    fit = primary_fit_score(character)
    setfit = set_fit_score(character)
    character.current_mod_score = round(avg * 0.62 + fit * 0.23 + coverage * 0.10 + setfit * 0.05, 1)
    character.main_issue = character_issue(character)
    character.action_recommendation = character_action(character)
    return character


def primary_fit_score(character: CharacterRecord) -> float:
    by_slot = {m.slot: m for m in character.mods}
    checks = [("arrow", character.recommended_primary_arrow), ("triangle", character.recommended_primary_triangle), ("cross", character.recommended_primary_cross)]
    ok = sum(1 for slot, rec in checks if by_slot.get(slot) and primary_matches(by_slot[slot].primary_stat, rec))
    return round(ok / len(checks) * 100, 1)


def set_fit_score(character: CharacterRecord) -> float:
    rec = norm_key(character.recommended_sets)
    if not rec:
        return 80.0
    return round(sum(1 for m in character.mods if norm_key(m.set_name) in rec) / max(1, len(character.mods)) * 100, 1)


def character_issue(character: CharacterRecord) -> str:
    if len(character.mods) < 6:
        return f"Only {len(character.mods)}/6 equipped mods found"
    by_slot = {m.slot: m for m in character.mods}
    arrow = by_slot.get("arrow")
    if arrow and "speed" in norm_key(character.recommended_primary_arrow) and stat_key(arrow.primary_stat) != "speed":
        return "Arrow primary is not Speed on a speed-dependent build"
    for slot, rec in [("triangle", character.recommended_primary_triangle), ("cross", character.recommended_primary_cross)]:
        mod = by_slot.get(slot)
        if mod and not primary_matches(mod.primary_stat, rec):
            return f"{slot.title()} primary {mod.primary_stat} differs from recommendation"
    weak = sorted([m for m in character.mods if m.mod_quality_score < 45], key=lambda m: m.mod_quality_score)
    if weak:
        return f"Weakest mod is {weak[0].slot} ({weak[0].mod_quality_score})"
    if character.current_mod_score < 65 and character.priority_tier.startswith(("P1", "P2")):
        return "Priority character below target mod score"
    return "No major issue detected"


def character_action(character: CharacterRecord) -> str:
    if character.priority_tier.startswith("P1") and character.current_mod_score < 75:
        return "Upgrade before raid with speed plus role-specific primary stats"
    if character.priority_tier.startswith("P2") and character.current_mod_score < 70:
        return "Improve after P1 using best fast/offense/survival mods"
    if character.priority_tier.startswith("P3") and character.current_mod_score >= 75:
        return "Potential donor if this character is not currently used"
    if character.current_mod_score < 55:
        return "Low-value mod set; upgrade when resources allow"
    return "Keep unless a proposed swap gives a clear priority gain"


def important_secondaries(mod: ModRecord) -> str:
    labels = [("speed", "speed"), ("offense_percent", "offense %"), ("health_percent", "health %"), ("protection_percent", "protection %"), ("potency", "potency"), ("tenacity", "tenacity"), ("crit_chance", "crit chance"), ("flat_offense", "flat offense")]
    return "; ".join(f"{label}: {mod.secondaries.get(key):g}" for key, label in labels if mod.secondaries.get(key, 0))


def why_good(mod: ModRecord) -> str:
    reasons: list[str] = []
    speed = mod.secondaries.get("speed", 0)
    if speed >= 20:
        reasons.append(f"{speed:g} speed")
    elif speed >= 15:
        reasons.append(f"solid speed ({speed:g})")
    if mod.secondaries.get("offense_percent", 0) >= 3 or (mod.slot == "cross" and stat_key(mod.primary_stat) in {"offense_percent", "flat_offense"}):
        reasons.append("offense value")
    if mod.slot == "triangle" and stat_key(mod.primary_stat) in {"crit_damage", "crit_chance"}:
        reasons.append("attacker triangle")
    if mod.secondaries.get("potency", 0) >= 4 or (mod.slot == "cross" and stat_key(mod.primary_stat) == "potency"):
        reasons.append("potency value")
    if mod.secondaries.get("health_percent", 0) + mod.secondaries.get("protection_percent", 0) >= 8:
        reasons.append("survival secondaries")
    if mod.mod_quality_score >= 70 and not reasons:
        reasons.append("high composite score")
    return "; ".join(reasons) if mod.mod_quality_score >= 65 or speed >= 15 else ""


def role_fit(mod: ModRecord, character: CharacterRecord) -> float:
    wants = ROLE_OVERRIDES.get(canonical_name(character.name, character.base_id), (None, None, None, None, None, default_wants(character.expected_role)))[5]
    score = 0.0
    if "speed" in wants and (mod.secondaries.get("speed", 0) >= 12 or (mod.slot == "arrow" and stat_key(mod.primary_stat) == "speed")):
        score += 18
    if "offense" in wants and (mod.secondaries.get("offense_percent", 0) >= 2 or stat_key(mod.primary_stat) in {"offense_percent", "flat_offense", "crit_damage", "crit_chance"}):
        score += 12
    if "crit" in wants and (mod.secondaries.get("crit_chance", 0) >= 2 or stat_key(mod.primary_stat) in {"crit_damage", "crit_chance"}):
        score += 10
    if "potency" in wants and (mod.secondaries.get("potency", 0) >= 3 or stat_key(mod.primary_stat) == "potency"):
        score += 12
    if "survival" in wants and (mod.secondaries.get("health_percent", 0) + mod.secondaries.get("protection_percent", 0) >= 5 or stat_key(mod.primary_stat) in {"health_percent", "protection_percent", "flat_health", "flat_protection"}):
        score += 10
    if "tenacity" in wants and (mod.secondaries.get("tenacity", 0) >= 3 or stat_key(mod.primary_stat) == "tenacity"):
        score += 8
    return score


def suggested_target_for_mod(mod: ModRecord, characters: list[CharacterRecord]) -> str:
    best_name, best_score = "", -999.0
    for character in characters:
        if not character.priority_tier.startswith(("P1", "P2")):
            continue
        current = next((m for m in character.mods if m.slot == mod.slot), None)
        if current and current.mod_quality_score >= mod.mod_quality_score - 5:
            continue
        score = role_fit(mod, character) + (30 if character.priority_tier.startswith("P1") else 15) + mod.mod_quality_score - (current.mod_quality_score if current else 0)
        if score > best_score:
            best_name, best_score = character.name, score
    return best_name if best_score >= 25 else ""


def find_good_mods_on_secondary_characters(characters: list[CharacterRecord]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for character in characters:
        if character.priority_tier.startswith(("P1", "P2")):
            continue
        for mod in character.mods:
            reason = why_good(mod)
            if not reason:
                continue
            target = suggested_target_for_mod(mod, characters)
            mod.keep_or_move = "move_candidate" if target else "keep"
            mod.recommended_target_if_move = target
            rows.append({"current_character": character.name, "slot": mod.slot, "set": mod.set_name, "primary": mod.primary_stat, "important_secondaries": important_secondaries(mod), "mod_quality_score": mod.mod_quality_score, "why_it_is_good": reason, "suggested_target_character": target, "priority": "High" if mod.secondaries.get("speed", 0) >= 20 or mod.mod_quality_score >= 82 else "Medium"})
    return sorted(rows, key=lambda r: (r["priority"] != "High", -r["mod_quality_score"]))


def replacement_type(character: CharacterRecord, slot: str) -> str:
    if slot == "arrow":
        return f"{character.recommended_sets} set with {character.recommended_primary_arrow} arrow"
    if slot == "triangle":
        return f"{character.recommended_sets} set with {character.recommended_primary_triangle} triangle"
    if slot == "cross":
        return f"{character.recommended_sets} set with {character.recommended_primary_cross} cross"
    return f"{character.recommended_sets} set with speed plus role secondaries"


def mod_problem(character: CharacterRecord, mod: ModRecord) -> str:
    if mod.mod_quality_score < 35:
        return f"Very weak mod score ({mod.mod_quality_score})"
    if mod.mod_quality_score < 50 and character.priority_tier.startswith("P1"):
        return f"Weak mod score for P1 ({mod.mod_quality_score})"
    if mod.level and mod.level < 15:
        return f"Mod level is {mod.level}, not 15"
    if mod.dots and mod.dots < 5:
        return f"Low dots/rarity ({mod.rarity_dots})"
    if mod.slot == "arrow" and "speed" in norm_key(character.recommended_primary_arrow) and stat_key(mod.primary_stat) != "speed":
        return "Arrow primary should usually be Speed"
    if mod.slot == "triangle" and not primary_matches(mod.primary_stat, character.recommended_primary_triangle):
        return f"Triangle primary {mod.primary_stat} does not match {character.recommended_primary_triangle}"
    if mod.slot == "cross" and not primary_matches(mod.primary_stat, character.recommended_primary_cross):
        return f"Cross primary {mod.primary_stat} does not match {character.recommended_primary_cross}"
    return ""


def find_bad_mods_on_priority_characters(characters: list[CharacterRecord]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for character in characters:
        if not character.priority_tier.startswith(("P1", "P2")):
            continue
        by_slot = {m.slot: m for m in character.mods}
        for slot in ["square", "arrow", "diamond", "triangle", "circle", "cross"]:
            mod = by_slot.get(slot)
            if not mod:
                problem = "Missing equipped mod in available data"
                urgency = "High" if character.priority_tier.startswith("P1") else "Medium"
            else:
                problem = mod_problem(character, mod)
                urgency = "High" if character.priority_tier.startswith("P1") and (mod.mod_quality_score < 50 or "primary" in problem.lower()) else "Medium" if problem else ""
            if problem:
                rows.append({"character_name": character.name, "priority_tier": character.priority_tier, "slot": slot, "current_mod_problem": problem, "suggested_replacement_type": replacement_type(character, slot), "urgency": urgency or "Low"})
    order = {"High": 0, "Medium": 1, "Low": 2}
    return sorted(rows, key=lambda r: (order.get(r["urgency"], 9), r["character_name"], r["slot"]))


def propose_swaps(characters: list[CharacterRecord], good_rows: list[dict[str, Any]] | None = None, bad_rows: list[dict[str, Any]] | None = None, max_swaps: int = 30) -> list[dict[str, Any]]:
    good_rows = good_rows if good_rows is not None else find_good_mods_on_secondary_characters(characters)
    bad_rows = bad_rows if bad_rows is not None else find_bad_mods_on_priority_characters(characters)
    by_name = {c.name: c for c in characters}
    donors: list[tuple[ModRecord, CharacterRecord, dict[str, Any]]] = []
    for row in good_rows:
        source = by_name.get(row["current_character"])
        if not source:
            continue
        mod = next((m for m in source.mods if m.slot == row["slot"] and m.mod_quality_score == row["mod_quality_score"]), None)
        if mod:
            donors.append((mod, source, row))

    swaps: list[dict[str, Any]] = []
    used_sources: set[tuple[str, str, float]] = set()
    used_targets: set[tuple[str, str]] = set()
    for bad in bad_rows:
        target = by_name.get(bad["character_name"])
        if not target:
            continue
        best = None
        for donor_mod, source, donor_row in donors:
            skey = (source.name, donor_mod.slot, donor_mod.mod_quality_score)
            tkey = (target.name, bad["slot"])
            if donor_mod.slot != bad["slot"] or skey in used_sources or tkey in used_targets:
                continue
            current = next((m for m in target.mods if m.slot == donor_mod.slot), None)
            current_score = current.mod_quality_score if current else 0
            gain = donor_mod.mod_quality_score - current_score
            fit = role_fit(donor_mod, target)
            total = gain + fit + (20 if target.priority_tier.startswith("P1") else 10)
            if gain >= 5 or fit >= 20:
                if best is None or total > best[0]:
                    best = (total, donor_mod, source, donor_row, current)
        if best is None:
            continue
        _, donor_mod, source, donor_row, current = best
        current_score = current.mod_quality_score if current else 0
        speed_gain = donor_mod.secondaries.get("speed", 0) - (current.secondaries.get("speed", 0) if current else 0)
        used_sources.add((source.name, donor_mod.slot, donor_mod.mod_quality_score))
        used_targets.add((target.name, donor_mod.slot))
        swaps.append({"move_priority": len(swaps) + 1, "source_character": source.name, "source_slot": donor_mod.slot, "target_character": target.name, "target_slot": donor_mod.slot, "reason": f"Fix {bad['current_mod_problem']}; donor has {donor_row['why_it_is_good']}", "expected_gain": f"quality +{donor_mod.mod_quality_score - current_score:.1f}; speed {speed_gain:+.0f}", "risk_or_note": "Recommendation only; verify set bonuses and current team usage before moving"})
        if len(swaps) >= max_swaps:
            break
    return swaps


def gear_relic(character: CharacterRecord) -> str:
    gear = clean(character.gear)
    relic = clean(character.relic_level)
    if relic and relic not in {"0", "0.0"}:
        return f"G{gear or '?'} / R{relic}"
    return f"G{gear or '?'}"


def priority_sort(priority: str) -> int:
    return 1 if priority.startswith("P1") else 2 if priority.startswith("P2") else 3 if priority.startswith("P3") else 9


def build_tables(characters: list[CharacterRecord], good: list[dict[str, Any]], bad: list[dict[str, Any]], swaps: list[dict[str, Any]], assumptions: list[dict[str, Any]]) -> dict[str, pd.DataFrame]:
    summary, detail = [], []
    for c in sorted(characters, key=lambda x: (priority_sort(x.priority_tier), x.name)):
        summary.append({"character_name": c.name, "gear/relic_level": gear_relic(c), "priority_tier": c.priority_tier, "current_mod_score": c.current_mod_score, "expected_role": c.expected_role, "recommended_sets": c.recommended_sets, "recommended_primary_arrow": c.recommended_primary_arrow, "recommended_primary_triangle": c.recommended_primary_triangle, "recommended_primary_cross": c.recommended_primary_cross, "main_issue": c.main_issue, "action_recommendation": c.action_recommendation})
        for m in c.mods:
            detail.append({"character_name": c.name, "slot": m.slot, "set": m.set_name, "rarity/dots": m.rarity_dots, "level": m.level, "primary_stat": m.primary_stat, "secondary_speed": m.secondaries.get("speed", 0.0), "secondary_offense_percent": m.secondaries.get("offense_percent", 0.0), "secondary_health_percent": m.secondaries.get("health_percent", 0.0), "secondary_protection_percent": m.secondaries.get("protection_percent", 0.0), "secondary_potency": m.secondaries.get("potency", 0.0), "secondary_tenacity": m.secondaries.get("tenacity", 0.0), "secondary_crit_chance": m.secondaries.get("crit_chance", 0.0), "secondary_flat_offense": m.secondaries.get("flat_offense", 0.0), "speed_rolls_estimate": m.speed_rolls_estimate, "mod_quality_score": m.mod_quality_score, "keep_or_move": m.keep_or_move, "recommended_target_if_move": m.recommended_target_if_move})
    return {
        SHEETS["characters_summary"]: pd.DataFrame(summary, columns=SUMMARY_COLS),
        SHEETS["mod_detail"]: pd.DataFrame(detail, columns=DETAIL_COLS),
        SHEETS["good_mods_on_secondary_characters"]: pd.DataFrame(good, columns=GOOD_COLS),
        SHEETS["bad_mods_on_priority_characters"]: pd.DataFrame(bad, columns=BAD_COLS),
        SHEETS["proposed_swaps"]: pd.DataFrame(swaps, columns=SWAP_COLS),
        SHEETS["assumptions"]: pd.DataFrame(assumptions, columns=["category", "item", "value"]),
    }


def export_to_excel(tables: dict[str, pd.DataFrame], output_path: Path) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet, frame in tables.items():
            frame.to_excel(writer, sheet_name=sheet, index=False)
        for sheet in tables:
            ws = writer.book[sheet]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                font_style = copy(cell.font); font_style.bold = True; cell.font = font_style
                alignment_style = copy(cell.alignment); alignment_style.wrap_text = True; cell.alignment = alignment_style
            for col in ws.columns:
                letter = col[0].column_letter
                width = min(max(max(len(str(cell.value or "")) for cell in col) + 2, 10), 55)
                ws.column_dimensions[letter].width = width
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    alignment_style = copy(cell.alignment); alignment_style.wrap_text = True; alignment_style.vertical = "top"; cell.alignment = alignment_style


def build_assumptions(fetch_result: FetchResult, meta_source: str, characters: list[CharacterRecord]) -> list[dict[str, Any]]:
    return [
        {"category": "source", "item": "data_source_used", "value": fetch_result.source},
        {"category": "source", "item": "extraction_date", "value": fetch_result.extraction_date},
        {"category": "source", "item": "mod_meta_report", "value": meta_source},
        {"category": "source", "item": "recommendation_source", "value": "SWGOH.gg Mod Meta Report when fetched or imported; otherwise ROLE_OVERRIDES/default local role rules in swgoh_mod_audit.py"},
        {"category": "source", "item": "source_errors", "value": " | ".join(fetch_result.errors[-12:]) if fetch_result.errors else "none"},
        {"category": "scoring", "item": "rules", "value": "Score combines speed, role-fit primaries, offense %, crit chance/damage, health %, protection %, defense %, potency, tenacity, dots and level. +20 speed is high priority."},
        {"category": "scoring", "item": "bad_primary_rules", "value": "Flags speed-dependent arrows without Speed, attacker triangles/crosses without offense value, debuffer crosses without Potency, weak mods, low dots and underleveled mods."},
        {"category": "limits", "item": "analysis_limits", "value": "Recommendations only. Unequipped mods are not available from public Comlink/player data. SWGOH.gg page layout can change. Speed rolls are estimated if missing."},
        {"category": "limits", "item": "sheet_name_note", "value": "Requested sheet good_mods_on_secondary_characters is exported as good_mods_on_secondary_chars because Excel sheet names are limited to 31 characters."},
        {"category": "priorities", "item": "priority_characters", "value": "P1: " + ", ".join(PRIORITY_1) + " | P2: " + ", ".join(PRIORITY_2) + " | P3: relic secondary characters not in P1/P2"},
        {"category": "summary", "item": "characters_loaded", "value": len(characters)},
        {"category": "summary", "item": "mods_loaded", "value": sum(len(c.mods) for c in characters)},
    ]


def process_audit(args: argparse.Namespace) -> Path:
    ally = str(args.ally_code or "").replace("-", "").replace(" ", "")
    if not ally and not args.input_json and not args.no_network:
        raise SystemExit("Missing --ally-code. Example: python .\\swgoh_mod_audit.py --ally-code 123456789")
    output_suffix = ally or "local_export"
    output = Path(args.output) if args.output else PROJECT_DIR / f"swgoh_mod_audit_{output_suffix}.xlsx"
    fetch_result = fetch_roster_data(ally, args.comlink_url, Path(args.input_json) if args.input_json else None, Path(args.export_dir), args.no_network)
    metadata = fetch_character_metadata(args.no_network)
    characters = fetch_mod_data(fetch_result, metadata)
    meta, meta_source = fetch_mod_meta_report(args.no_network, Path(args.export_dir))
    for character in characters:
        score_character_modding(character, meta)
    good = find_good_mods_on_secondary_characters(characters)
    bad = find_bad_mods_on_priority_characters(characters)
    swaps = propose_swaps(characters, good, bad, args.max_swaps)
    assumptions = build_assumptions(fetch_result, meta_source, characters)
    export_to_excel(build_tables(characters, good, bad, swaps, assumptions), output)
    return output


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate a SWGOH equipped-mod audit Excel workbook.")
    parser.add_argument("--ally-code", default=ALLY_CODE_DEFAULT, help="SWGOH ally code, required unless using --input-json or --no-network local exports")
    parser.add_argument("--output", default=None)
    parser.add_argument("--export-dir", default=str(DEFAULT_EXPORT_DIR))
    parser.add_argument("--input-json", default=None)
    parser.add_argument("--comlink-url", default=os.getenv("SWGOH_COMLINK_URL", "http://localhost:3000"))
    parser.add_argument("--no-network", action="store_true")
    parser.add_argument("--max-swaps", type=int, default=30)
    return parser.parse_args()


def main() -> None:
    output = process_audit(parse_args())
    print(f"Wrote {output}")


if __name__ == "__main__":
    main()
