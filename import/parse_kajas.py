#!/usr/bin/env python3
"""
Egyszeri importáló script: beolvassa a kajas.xlsx fájlt, és legyártja a
DEFICEAT app formátumának megfelelő customFoods[] és recipes[] listákat
(JSON), amelyek aztán az app "Adatok importálása" funkciójával (a meglévő
export JSON-ba belefésülve) vihetők be a telefonra.

Futtatás: python3 parse_kajas.py <bemenet.xlsx> <kimenet.json>
"""
import sys
import json
import random
import re
import string
import time
import openpyxl

RCAT = {
    'breakfast': 'rcat_breakfast',
    'snack': 'rcat_snack',
    'lunch': 'rcat_lunch',
    'dinner': 'rcat_dinner',
    'dip': 'rcat_dip',
    'sauce': 'rcat_sauce',
    'bakery': 'rcat_bakery',
}

COOK_TAGS = {
    'főzni': ['Főzni kell'],
    'sütni': ['Sütni kell'],
    'mindkettő': ['Főzni kell', 'Sütni kell'],
    'egyik sem': ['Gyorsan elkészíthető'],
}


def uid():
    return ''.join(random.choices(string.ascii_lowercase + string.digits, k=8)) + format(int(time.time() * 1000), 'x')


def norm(s):
    if s is None:
        return ''
    return re.sub(r'\s+', ' ', str(s)).strip()


def num(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(',', '.').strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_grams(unit_str):
    """Visszaadja a grammban (ill. ml-ben, amit az app 1:1 arányban kezel g-mal)
    kifejezett mennyiséget, ha a szöveg egyértelműen tartalmaz egy 'szám + g/ml'
    mintát (pl. '175 g', '2 adag_100 g', '100 ml'), különben None."""
    if not unit_str:
        return None
    m = re.search(r'([\d.,]+)\s*(g|ml)\b', str(unit_str), re.IGNORECASE)
    if m:
        try:
            return float(m.group(1).replace(',', '.'))
        except ValueError:
            return None
    return None


def parse_leading_count(unit_str):
    """'2 adag' -> 2.0, '8 db' -> 8.0, '1 adag (1,5 pala)' -> 1.0"""
    if not unit_str:
        return 1.0
    m = re.match(r'^\s*([\d.,]+)', str(unit_str))
    if m:
        try:
            return float(m.group(1).replace(',', '.'))
        except ValueError:
            return 1.0
    return 1.0


def load_grid(ws):
    """Teljes lapot memóriába tölt (sor,oszlop)-indexeléssel, 0-alapú."""
    return list(ws.iter_rows(values_only=True))


def find_blocks(grid):
    """Megkeresi a 'adag' fejléc-token minden előfordulását: (sor, oszlop),
    ahol a cím a (sor, oszlop-1) cellában van."""
    blocks = []
    for r, row in enumerate(grid):
        for c, val in enumerate(row):
            if val is not None and norm(val).lower() == 'adag' and c > 0:
                title = grid[r][c - 1]
                if title:
                    blocks.append((r, c))
    return blocks


def parse_block(grid, r, c):
    """Egy recept-blokk feldolgozása a fejléc (r,c) pozíciójától.
    Visszaad: name, ingredients[(name, per100grams-or-None, amount-or-100, kcal,carb,prot,fat)], batch_count, per_batch_totals, per_unit_totals"""
    name = norm(grid[r][c - 1])
    ingredients = []
    rr = r + 1
    totals = []  # az 'Összesen:' sorok (lehet 1 vagy 2)
    nrows = len(grid)
    while rr < nrows:
        row = grid[rr]
        cell_name = row[c - 1] if c - 1 < len(row) else None
        if cell_name is None:
            break
        cname = norm(cell_name)
        if cname.lower().startswith('összesen'):
            unit = row[c] if c < len(row) else None
            kcal = num(row[c + 1]) if c + 1 < len(row) else 0
            carb = num(row[c + 2]) if c + 2 < len(row) else 0
            prot = num(row[c + 3]) if c + 3 < len(row) else 0
            fat = num(row[c + 4]) if c + 4 < len(row) else 0
            totals.append({'unit': norm(unit), 'kcal': kcal, 'carb': carb, 'prot': prot, 'fat': fat})
            rr += 1
            continue
        if totals:
            break  # az Összesen sor(ok) utáni üres/új blokk
        unit = row[c] if c < len(row) else None
        kcal = num(row[c + 1]) if c + 1 < len(row) else 0
        carb = num(row[c + 2]) if c + 2 < len(row) else 0
        prot = num(row[c + 3]) if c + 3 < len(row) else 0
        fat = num(row[c + 4]) if c + 4 < len(row) else 0
        ingredients.append({'name': cname, 'unit': norm(unit), 'kcal': kcal, 'carb': carb, 'prot': prot, 'fat': fat})
        rr += 1
    return name, ingredients, totals


def build_recipe(name, ingredients, totals, categories):
    ing_out = []
    total_mass = 0.0
    sum_kcal = sum_carb = sum_prot = sum_fat = 0.0
    for ing in ingredients:
        grams = parse_grams(ing['unit'])
        if grams and grams > 0:
            amount = grams
            per100 = {
                'kcal': ing['kcal'] * 100 / grams,
                'carb': ing['carb'] * 100 / grams,
                'prot': ing['prot'] * 100 / grams,
                'fat': ing['fat'] * 100 / grams,
                'fiber': 0, 'sugar': 0, 'salt': 0,
            }
            ing_name = ing['name']
        else:
            amount = 100.0
            per100 = {'kcal': ing['kcal'], 'carb': ing['carb'], 'prot': ing['prot'], 'fat': ing['fat'],
                      'fiber': 0, 'sugar': 0, 'salt': 0}
            ing_name = f"{ing['name']} ({ing['unit']})" if ing['unit'] else ing['name']
        ing_out.append({'name': ing_name, 'per100': per100, 'amount': amount})
        total_mass += amount
        sum_kcal += per100['kcal'] * amount / 100
        sum_carb += per100['carb'] * amount / 100
        sum_prot += per100['prot'] * amount / 100
        sum_fat += per100['fat'] * amount / 100

    if total_mass <= 0:
        return None, None

    per100_final = {
        'kcal': sum_kcal / total_mass * 100,
        'carb': sum_carb / total_mass * 100,
        'prot': sum_prot / total_mass * 100,
        'fat': sum_fat / total_mass * 100,
        'fiber': 0, 'sugar': 0, 'salt': 0,
    }
    batch_count = parse_leading_count(totals[0]['unit']) if totals else 1.0
    serving_size = total_mass / batch_count if batch_count else total_mass

    # Validáció: az általunk számolt tétel-összeg egyezzen a forrás "Összesen" sorával (kerekítési hiba < 2 kcal)
    check = None
    if totals:
        expect = totals[0]
        diff = abs(sum_kcal - expect['kcal'])
        check = {
            'ok': diff < 2.0,
            'computed_batch_kcal': round(sum_kcal, 1),
            'sheet_batch_kcal': expect['kcal'],
            'diff': round(diff, 2),
        }

    recipe = {
        'id': uid(),
        'name': name,
        'ingredients': ing_out,
        'totalMass': round(total_mass, 1),
        'per100': {k: round(v, 2) for k, v in per100_final.items()},
        'image': None,
        'servingSize': round(serving_size, 1),
        'categories': categories,
        'tags': [],
    }
    return recipe, check


def parse_ertekek(ws):
    grid = load_grid(ws)
    foods = []
    current_group = None
    for row in grid:
        name = row[0]
        unit = row[1] if len(row) > 1 else None
        kcal = row[2] if len(row) > 2 else None
        if name and unit is None and kcal is None:
            current_group = norm(name)
            continue
        if name == 'Név':
            continue
        if not name or kcal is None:
            continue
        nm = norm(name)
        u = norm(unit)
        grams = parse_grams(u)
        carb = num(row[3]) if len(row) > 3 else 0
        prot = num(row[4]) if len(row) > 4 else 0
        fat = num(row[5]) if len(row) > 5 else 0
        kcalv = num(kcal)
        if grams and grams > 0 and abs(grams - 100) > 0.01:
            factor = 100 / grams
            per100 = {'kcal': kcalv * factor, 'carb': carb * factor, 'prot': prot * factor, 'fat': fat * factor,
                       'fiber': 0, 'sugar': 0, 'salt': 0}
        else:
            per100 = {'kcal': kcalv, 'carb': carb, 'prot': prot, 'fat': fat, 'fiber': 0, 'sugar': 0, 'salt': 0}
            if not grams:
                nm = f"{nm} ({u})" if u else nm
        tags = [current_group] if current_group else []
        foods.append({
            'id': uid(),
            'name': nm,
            'brand': '',
            'per100': {k: round(v, 2) for k, v in per100.items()},
            'barcode': '',
            'tags': tags,
        })
    return foods


def parse_egyeni_tags(ws, name_col=0, kaja_col=2, cook_col=8):
    """Egy '-egyéni' lap neve szerinti címke-térképe: {trimmelt név: [tag,...]}"""
    grid = load_grid(ws)
    tag_map = {}
    for row in grid:
        name = row[name_col] if name_col < len(row) else None
        if not name or norm(name) == 'Név':
            continue
        nm = norm(name)
        tags = set(tag_map.get(nm, []))
        kaja = row[kaja_col] if kaja_col is not None and kaja_col < len(row) else None
        if kaja:
            tags.add(norm(kaja))
        cook = row[cook_col] if cook_col is not None and cook_col < len(row) else None
        if cook:
            for t in COOK_TAGS.get(norm(cook).lower(), []):
                tags.add(t)
        tag_map[nm] = list(tags)
    return tag_map


def main():
    src = sys.argv[1] if len(sys.argv) > 1 else '/mnt/user-data/uploads/236126d6-kajas.xlsx'
    dst = sys.argv[2] if len(sys.argv) > 2 else '/tmp/kajas_import.json'

    wb = openpyxl.load_workbook(src, data_only=True, read_only=True)

    # 1) értékek -> customFoods
    custom_foods = parse_ertekek(wb['értékek'])

    # 2) tápanyag táblázatok -> recipes
    sheet_categories = {
        'Reggeli-Tápanyag táblázat': [RCAT['breakfast']],
        '10_16-Tápanyag táblázat': [RCAT['snack']],
        'Dips,Öntét,Kenőcs-Táp. táblázat': [RCAT['dip'], RCAT['sauce']],
        'Péktermékek-Tápanyag táblázat': [RCAT['bakery']],
    }
    tag_sheets = {
        'Reggeli-Tápanyag táblázat': ('Reggeli-egyéni', 0, 2, 8),
        '10_16-Tápanyag táblázat': ('10_16-egyéni', 0, 2, 8),
        'E_V_K-Tápanyag táblázat': ('E_V_K-egyéni', 0, 2, 8),
        'Dips,Öntét,Kenőcs-Táp. táblázat': ('Dips, Öntét, Kenőcs-egyéni', 0, 2, 8),
        'Péktermékek-Tápanyag táblázat': ('Péktermékek-egyéni', 0, 1, 8),
    }

    recipes = []
    checks = []
    seen_names = {}  # name -> recipe dict (E_V_K duplikált Ebéd/Vacsora blokkok összevonásához)

    for sheet_name, cats in sheet_categories.items():
        ws = wb[sheet_name]
        grid = load_grid(ws)
        for (r, c) in find_blocks(grid):
            name, ingredients, totals = parse_block(grid, r, c)
            if not ingredients or not totals:
                continue
            recipe, check = build_recipe(name, ingredients, totals, list(cats))
            if recipe is None:
                continue
            recipes.append(recipe)
            checks.append((sheet_name, name, check))

    # E_V_K-Tápanyag táblázat: oldalankénti (Ebéd/Vacsora) feldolgozás, dupla név esetén kategória-unió
    ws = wb['E_V_K-Tápanyag táblázat']
    grid = load_grid(ws)
    # a felső "Ebéd"/"Vacsora" címke-sor oszloponkénti kiterjesztése
    top_row = grid[0]
    col_label = {}
    cur = None
    for c, v in enumerate(top_row):
        if v:
            cur = norm(v)
        col_label[c] = cur
    for (r, c) in find_blocks(grid):
        if r == 0:
            continue
        label = col_label.get(c - 1) or col_label.get(c)
        cat = RCAT['lunch'] if label == 'Ebéd' else (RCAT['dinner'] if label == 'Vacsora' else None)
        name, ingredients, totals = parse_block(grid, r, c)
        if not ingredients or not totals:
            continue
        key = norm(name)
        if key in seen_names:
            if cat and cat not in seen_names[key]['categories']:
                seen_names[key]['categories'].append(cat)
            continue
        recipe, check = build_recipe(name, ingredients, totals, [cat] if cat else [])
        if recipe is None:
            continue
        seen_names[key] = recipe
        recipes.append(recipe)
        checks.append(('E_V_K-Tápanyag táblázat', name, check))

    # Címkék hozzárendelése a '-egyéni' lapokról, név szerint
    for sheet_name, (tag_sheet, name_col, kaja_col, cook_col) in tag_sheets.items():
        if tag_sheet not in wb.sheetnames:
            continue
        tag_map = parse_egyeni_tags(wb[tag_sheet], name_col, kaja_col, cook_col)
        for recipe in recipes:
            key = norm(recipe['name'])
            if key in tag_map:
                for tag in tag_map[key]:
                    if tag not in recipe['tags']:
                        recipe['tags'].append(tag)

    # Azonos nevű receptek összevonása (ugyanaz az étel több fülön is szerepelhet,
    # pl. reggelire és uzsonnára is, vagy reggelire és péktermékként is) — a
    # kategóriák és címkék uniója kerül egyetlen recept-rekordba.
    merged = {}
    order = []
    for r in recipes:
        key = norm(r['name'])
        if key in merged:
            base = merged[key]
            for cat in r['categories']:
                if cat not in base['categories']:
                    base['categories'].append(cat)
            for tag in r['tags']:
                if tag not in base['tags']:
                    base['tags'].append(tag)
        else:
            merged[key] = r
            order.append(key)
    recipes = [merged[k] for k in order]

    out = {'customFoods_new': custom_foods, 'recipes_new': recipes}
    with open(dst, 'w', encoding='utf-8') as f:
        json.dump(out, f, ensure_ascii=False, indent=2)

    # --- összefoglaló jelentés ---
    print(f'customFoods: {len(custom_foods)} db')
    print(f'recipes: {len(recipes)} db')
    bad = [c for c in checks if c[2] and not c[2]['ok']]
    print(f'validációs eltérés: {len(bad)} / {len(checks)}')
    for sheet, name, check in bad:
        print('  ELTÉRÉS:', sheet, '|', name, '|', check)
    tagged = sum(1 for r in recipes if r['tags'])
    print(f'címkével ellátott receptek: {tagged} / {len(recipes)}')


if __name__ == '__main__':
    main()
