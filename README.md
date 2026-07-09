# SWGOH Mod Audit

Audit local des mods equipes SWGOH a partir de l'ally code fourni par l'utilisateur.

Le script tente les sources dans cet ordre :

1. `swgoh-comlink` via `comlink-python`, si le service local est disponible.
2. Appel REST direct sur `swgoh-comlink` (`http://localhost:3000/player`).
3. API/pages publiques SWGOH.gg.
4. Export local JSON/CSV dans `data_exports/`.

Le fichier produit par defaut est :

```powershell
swgoh_mod_audit_<ALLY_CODE>.xlsx
```

## Installation

Depuis le dossier du projet clone :

```powershell
python -m pip install -r requirements.txt
```

Optionnel, pour utiliser le client Python Comlink :

```powershell
python -m pip install git+https://github.com/swgoh-utils/comlink-python.git
```

Il faut aussi lancer le service `swgoh-comlink` localement pour utiliser la source prioritaire. Par defaut le script cherche `http://localhost:3000`. Tu peux changer avec `--comlink-url` ou la variable `SWGOH_COMLINK_URL`.

## Lancer l'audit

```powershell
python .\swgoh_mod_audit.py --ally-code 123456789
```

Avec un chemin de sortie explicite :

```powershell
python .\swgoh_mod_audit.py --ally-code 123456789 --output .\swgoh_mod_audit_123456789.xlsx
```

Sans reseau, uniquement a partir d'un export local :

```powershell
python .\swgoh_mod_audit.py --no-network
```

## Export local si l'API ne fonctionne pas

Mettre les fichiers dans :

```text
data_exports/
```

Formats acceptes :

- `player.json` : payload complet Comlink ou SWGOH.gg avec roster et mods equipes.
- `mods.csv` : une ligne par mod, avec au minimum `character_name`, `slot`, `set`, `level`, `primary_stat` et les secondaires utiles.
- `characters.csv` : optionnel, pour ajouter `character_name`, `gear`, `relic_level`, `base_id`.

Colonnes utiles pour `mods.csv` :

```text
character_name,slot,set,rarity/dots,level,primary_stat,secondary_speed,secondary_offense_percent,secondary_health_percent,secondary_protection_percent,secondary_potency,secondary_tenacity,secondary_crit_chance,secondary_flat_offense
```

## Modifier les priorites

Dans `swgoh_mod_audit.py`, ajuste :

- `PRIORITY_1`
- `PRIORITY_2`
- `ROLE_OVERRIDES`

La priorite 3 est calculee automatiquement : personnages relic qui ne sont pas en P1/P2.

Note Excel : l'onglet demande `good_mods_on_secondary_characters` depasse la limite Excel de 31 caracteres. Le classeur l'ecrit sous `good_mods_on_secondary_chars` et documente l'alias dans `assumptions`.
## Comlink local utilise ici

Dans cette session, Docker et Node/npm n'etaient pas disponibles. Le binaire Windows `swgoh-comlink-4.4.0.exe` a donc ete telecharge dans :

```text
comlink/
```

La release `4.4.1` a ete testee mais n'a pas demarre sur cette machine a cause d'une erreur interne `pkg`/V8. La version `4.4.0` tourne correctement sur `http://localhost:3000`.

Pour relancer Comlink manuellement :

```powershell
cd comlink
.\swgoh-comlink-4.4.0.exe -n "SWGOH Mod Audit"
```

Puis, dans une autre fenetre PowerShell :

```powershell
cd swgoh-mod-audit
python .\swgoh_mod_audit.py --ally-code 123456789
```
