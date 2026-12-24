#!/usr/bin/env python3
"""
A kajas_import.json (352 recept + 201 egyéni termék, csak magyarul) és a
translations.json (724 egyedi recept-/hozzávaló-név -> {de,en}) összefésülése:
előállítja a végleges recipes-data.js-t, amiben minden recept neve és minden
hozzávaló neve {hu,de,en} objektum (a customFoods_new nevei szándékosan
maradnak sima magyar stringek -- ld. a beszélgetésben egyeztetett kört).

Futtatás: python3 build_recipes_data.py
"""
import json

KAJAS_PATH = '/tmp/kajas_import.json'
TRANSLATIONS_PATH = '/home/claude/deficeat/import/translations.json'
OUT_PATH = '/home/claude/deficeat/recipes-data.js'


def localize(hu_name, translations, missing):
    entry = translations.get(hu_name)
    if entry is None:
        missing.add(hu_name)
        return {'hu': hu_name, 'de': hu_name, 'en': hu_name}
    return {'hu': hu_name, 'de': entry.get('de', hu_name), 'en': entry.get('en', hu_name)}


def main():
    with open(KAJAS_PATH, encoding='utf-8') as f:
        data = json.load(f)
    with open(TRANSLATIONS_PATH, encoding='utf-8') as f:
        translations = json.load(f)

    missing = set()
    recipes_out = []
    for r in data['recipes_new']:
        r2 = dict(r)
        r2['name'] = localize(r['name'], translations, missing)
        new_ings = []
        for ing in r['ingredients']:
            ing2 = dict(ing)
            ing2['name'] = localize(ing['name'], translations, missing)
            new_ings.append(ing2)
        r2['ingredients'] = new_ings
        recipes_out.append(r2)

    out = {'customFoods_new': data['customFoods_new'], 'recipes_new': recipes_out}

    with open(OUT_PATH, 'w', encoding='utf-8') as f:
        f.write('// Automatikusan generált adatfájl Anita kajas.xlsx táblázatából — ne szerkeszd kézzel.\n')
        f.write('// A recept- és hozzávaló-nevek háromnyelvűek (hu/de/en); a customFoods_new nevei szándékosan magyarok maradtak.\n')
        f.write('const KAJAS_IMPORT = ')
        json.dump(out, f, ensure_ascii=False, separators=(',', ':'))
        f.write(';\n')

    print(f"recipes_new: {len(recipes_out)}")
    print(f"customFoods_new: {len(out['customFoods_new'])}")
    print(f"missing translations: {len(missing)}")
    if missing:
        print("--- missing (first 30) ---")
        for m in list(missing)[:30]:
            print(repr(m))


if __name__ == '__main__':
    main()
