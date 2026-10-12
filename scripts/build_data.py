#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Construiește data.json (+ pozele optimizate, dacă există) pentru aplicația de raportare
a investigațiilor de teren – Parc eolian Green Labs, zona Tecuci, jud. Galați.

Surse:
  - Parc elian_zona N_Brahasesti _fise foraje +lab.xlsx / Parc elian_zona S_Nicoresti-Munteni _fise foraje +lab.xlsx
    (fișele formatate ale forajelor, o foaie per foraj: antet cu Stereo 70 x/y și cota RNMN, stratificație,
     probe cu rezultate de laborator, apă, SPT)  – versiunile din „08_input studiu geo” (05.07.2026)
  - Centralizator_laborator_GreenLabs.xlsx (foile „Probe laborator”, „SPT”, „Foraje”) – extras 05.07.2026
  - Plan_foraje_CPT_GreenLabs_v3_D24m.kml (forajele proiectate F1–F24 + CPT-urile proiectate)
  - cpt.json (generat de build_cpt.py) – pentru legătura foraj ↔ CPT-urile turbinei și sumarul CPT
  - scripts/intervale_pietris.csv (intervalele cu pietriș din tabelul „Eolian Green Labs (coordonate foraje + intervale pietris).pdf”)
  - scripts/meteo.json (Open-Meteo archive, opțional); foldere de poze photos-src/<ID> (opțional)

Rulare (din folderul aplicației):
  python3 scripts/build_data.py --fise-n "../08_input studiu geo/Parc elian_zona N_Brahasesti _fise foraje +lab.xlsx" \
     --fise-s "../08_input studiu geo/Parc elian_zona S_Nicoresti-Munteni _fise foraje +lab.xlsx" \
     --lab "../08_input studiu geo/Centralizator_laborator_GreenLabs.xlsx" \
     --kml-plan "../03_Planuri de situatie/Plan_foraje_CPT_GreenLabs_v3_D24m.kml" \
     --cpt cpt.json --meteo scripts/meteo.json --poze "../poze" --out .

Conversia Stereo 70 → WGS84 folosește pyproj (EPSG:3844 → EPSG:4326); fără pyproj se citește scripts/foraje_wgs84.json
(cache scris la ultima rulare cu pyproj).
"""
import argparse, csv, html, json, math, os, re, datetime
import openpyxl

MAX_W, THUMB_W, QUALITY = 1200, 420, 68
ZONE_NUME = {'N': 'Zona N – Brăhășești', 'S': 'Zona S – Nicorești–Munteni'}
ZONE_SCURT = {'N': 'zona N', 'S': 'zona S'}
# grupurile CPT (plan v3): F<nr>-<turbina>
STATII = {'F1_statie1': ('Stația 1 – 110/33 kV', 'STATIE 1 - 110/33 kV'), 'F2_statie2': ('Stația 2 – 400/110/33 kV', 'STATIE 2 - 400/110/33 kV')}
ADANCIME_PROIECTATA = 40.0


def fnum(v):
    if v is None: return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace(',', '.')
    if s in ('', '--', '-', 'None', '—'): return None
    try: return float(s)
    except ValueError: return None


def rdepth(d):
    """adâncimile din fișe de tip 8,995 / 11,99 sunt artefacte de formatare -> rotunjire la 0,01 / întreg."""
    d = round(float(d), 3)
    if abs(d - round(d)) < 0.015: return float(round(d))
    return round(d, 2)


def clean_desc(s):
    s = re.sub(r'\s+', ' ', str(s)).strip(' ,')
    s = s.replace('Nisi fin', 'Nisip fin').replace('consist./vârtos', 'consistent/ vârtos').replace('↗', '')
    s = re.sub(r'\s*/\s*', ' / ', s)
    s = re.sub(r'\s+,', ',', s)
    return s.strip()


def merge_desc(descs):
    """mai multe descrieri în același strat (de regulă doar starea diferă): 'X, consistent / vârtos'."""
    uniq = []
    for d in descs:
        if d not in uniq: uniq.append(d)
    if len(uniq) == 1: return uniq[0]
    base = uniq[0].rsplit(',', 1)
    if len(base) == 2 and all(u.rsplit(',', 1)[0] == base[0] for u in uniq):
        states = []
        for u in uniq:
            for st in u.rsplit(',', 1)[1].split('/'):
                st = st.strip()
                if st and st not in states: states.append(st)
        return f"{base[0]}, {' / '.join(states)}"
    return ' | '.join(uniq)


def parse_fisa(ws):
    rows = list(ws.iter_rows(values_only=True))
    x = y = z0 = None; water = []; descs = []; bounds = []; bottom = 0.0; spt = []
    for r in rows:
        if r[0] == 'nr.foraj/ turbina': break
        if r[7] == 'Coord. Stereo 70' and x is None: x, y = fnum(r[9]), fnum(r[15])
        d = r[3]
        if isinstance(d, (int, float)):
            d = rdepth(d)
            if d == 0 and isinstance(r[2], (int, float)) and z0 is None: z0 = float(r[2])
            bottom = max(bottom, d)
            if isinstance(r[1], (int, float)) and r[1] > 0 and (not bounds or d > bounds[-1] + 1e-6): bounds.append(d)
            if isinstance(r[7], str) and r[7].strip(): descs.append((d, r[7]))
            if isinstance(r[5], str) and r[5].strip() and r[5].strip() != 'm' and not r[5].startswith('NA-') and not r[5].startswith('INF'):
                water.append((d, r[5].strip()))
        if isinstance(r[35], str) and r[35].strip() and r[37] is not None:
            m = re.match(r'([\d,.]+)\s*[_\-–]\s*([\d,.]+)', r[35].strip())
            if m: spt.append({'de': fnum(m.group(1)), 'la': fnum(m.group(2)), 'valori': str(r[36]).replace('_', '-'), 'N': int(r[37])})
    if bottom > (bounds[-1] if bounds else 0) + 1e-6: bounds.append(bottom)
    layers = []; top = 0.0
    for bot in bounds:
        ds = [clean_desc(t) for d, t in descs if top < d <= bot + 1e-6]
        if not ds and layers: ds = [layers[-1]['descriere']]
        desc = merge_desc(ds) if ds else '—'
        # „Sol veg.=0,4m\nArgilă …” -> strat de sol vegetal + stratul propriu-zis
        m = re.match(r'Sol veg\.?\s*=?\s*([\d,.]+)\s*m\s*(.*)$', desc, re.S)
        if m and top == 0.0:
            sv = fnum(m.group(1)) or 0.3
            layers.append({'de': 0.0, 'la': sv, 'descriere': 'Sol vegetal'})
            top = sv; desc = clean_desc(m.group(2)) or desc
        layers.append({'de': top, 'la': bot, 'descriere': desc}); top = bot
    for k, L in enumerate(layers): L['nr'] = k + 1
    return {'x': x, 'y': y, 'cota': z0, 'water': water, 'straturi': layers, 'adancime': bottom, 'spt': spt}


def parse_lab(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb['Probe laborator']; by = {}
    keys = ['A', 'P', 'N', 'G', 'B', 'w', 'wL', 'wP', 'IP', 'IC', 'gama', 'gama_d', 'n', 'e', 'J', 'Sr', 'M23', 'ep2', 'ep3', 'im3', 'sigma0', 'phi', 'c', 'cu', 'qu']
    for r in ws.iter_rows(min_row=3, values_only=True):
        if not r[1] or not r[2]: continue
        item = {'proba': str(r[2]).strip(), 'tip': 'US' if str(r[3]).startswith('netulb') else 'S', 'netulburata': str(r[3]).startswith('netulb'),
                'adancime': fnum(r[4]), 'cota_teren': fnum(r[5]), 'cota': fnum(r[6]), 'denumire': clean_desc(re.sub(r'^Sol veg\.?\s*=?\s*[\d,.]+\s*m\s*', '', str(r[7]))) if r[7] else None}
        for k, v in zip(keys, r[8:33]): item[k] = fnum(v)
        if item['IC'] is None and item['w'] is not None and item['wL'] is not None and item['IP']: item['IC'] = round((item['wL'] - item['w']) / item['IP'], 2)
        by.setdefault(str(r[1]).strip(), []).append(item)
    for f in by: by[f].sort(key=lambda p: (p['adancime'] or 0, p['proba']))
    spt = {}
    for r in wb['SPT'].iter_rows(min_row=2, values_only=True):
        if not r[1] or r[4] is None: continue
        m = re.match(r'([\d,.]+)\s*[_\-–]\s*([\d,.]+)', str(r[2]).strip())
        if not m: continue
        spt.setdefault(str(r[1]).strip(), []).append({'de': fnum(m.group(1)), 'la': fnum(m.group(2)), 'valori': str(r[3]).replace('_', '-'), 'N': int(r[4])})
    foraje = {}
    for r in wb['Foraje'].iter_rows(min_row=2, values_only=True):
        if r[1] and r[1] != 'TOTAL': foraje[str(r[1]).strip()] = {'zona': r[0], 'fisa': r[2], 'E': fnum(r[3]), 'N': fnum(r[4]), 'cota': fnum(r[5])}
    return by, spt, foraje


def read_kml_plan(path):
    s = open(path, encoding='utf-8').read(); bores = {}; cpts = {}
    for p in re.findall(r'<Placemark>(.*?)</Placemark>', s, re.S):
        n = html.unescape(re.search(r'<name>(.*?)</name>', p, re.S).group(1).strip())
        c = re.search(r'<coordinates>(.*?)</coordinates>', p, re.S)
        if not c: continue
        x = c.group(1).split()[0].split(','); ll = (round(float(x[1]), 7), round(float(x[0]), 7))
        m = re.match(r'F(\d+)-([A-Za-z0-9]+)', n)
        if m: bores[m.group(2)] = {'grup': f'{int(m.group(1)):02d}', 'lat': ll[0], 'lon': ll[1]}
        m = re.match(r'CPT(\d+)\.(\d)$', n)
        if m: cpts[f'CPT-{int(m.group(1)):02d}.{m.group(2)}'] = {'grup': f'{int(m.group(1)):02d}', 'lat': ll[0], 'lon': ll[1]}
    return bores, cpts


def dist(a, b, c, d):
    if None in (a, b, c, d): return None
    R = 6371000; t = math.pi / 180; dl = (c - a) * t; dn = (d - b) * t
    h = math.sin(dl / 2) ** 2 + math.cos(a * t) * math.cos(c * t) * math.sin(dn / 2) ** 2
    return 2 * R * math.asin(math.sqrt(h))


def process_photos(folder, out_dir, rel, iid):
    from PIL import Image, ImageOps
    os.makedirs(out_dir, exist_ok=True)
    files = sorted((f for f in os.listdir(folder) if re.search(r'\.jpe?g$|\.png$', f, re.I)), key=str.lower)
    fise, pics, n, nf = [], [], 0, 0
    for f in files:
        is_fisa = 'fisa' in f.lower()
        src = os.path.join(folder, f)
        try: im = ImageOps.exif_transpose(Image.open(src)).convert('RGB')
        except Exception as e: print('  ! poza ignorată', src, e); continue
        if is_fisa: nf += 1; name = f'fisa{nf}'
        else: n += 1; name = f'{n:02d}'
        for w, suffix in ((MAX_W, ''), (THUMB_W, 't_')):
            dst = os.path.join(out_dir, f'{suffix}{name}.jpg')
            if os.path.exists(dst) and os.path.getmtime(dst) >= os.path.getmtime(src): continue
            img = im.copy(); img.thumbnail((w, w)); img.save(dst, 'JPEG', quality=QUALITY, optimize=True, progressive=True)
        entry = {'src': f'{rel}/{name}.jpg', 'thumb': f'{rel}/t_{name}.jpg', 'original': f, 'w': im.width, 'h': im.height}
        m = re.search(r'(\d{4}-\d{2}-\d{2}) at (\d{2})\.(\d{2})', f)
        if m: entry['timestamp'] = f'{m.group(1)} {m.group(2)}:{m.group(3)}'
        (fise if is_fisa else pics).append(entry)
    return fise, pics


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--fise-n', required=True); ap.add_argument('--fise-s', required=True); ap.add_argument('--lab', required=True)
    ap.add_argument('--kml-plan', required=True); ap.add_argument('--cpt', default='cpt.json'); ap.add_argument('--meteo', default=None)
    ap.add_argument('--poze', default=None); ap.add_argument('--pietris', default=os.path.join(os.path.dirname(__file__), 'intervale_pietris.csv'))
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    here = os.path.dirname(os.path.abspath(__file__))

    lab, spt_all, foraje_meta = parse_lab(a.lab)
    bores_plan, cpts_plan = read_kml_plan(a.kml_plan)
    pietris = {}
    if os.path.exists(a.pietris):
        with open(a.pietris, encoding='utf-8-sig') as fh:
            for r in csv.DictReader(fh, delimiter=';'): pietris[r['foraj'].strip()] = r['intervale_pietris'].strip()
    cptj = json.load(open(a.cpt, encoding='utf-8')) if os.path.exists(a.cpt) else {'meta': {}, 'teste': []}
    tests = cptj['teste']

    # Stereo 70 -> WGS84
    cache_path = os.path.join(here, 'foraje_wgs84.json'); cache = {}
    try:
        from pyproj import Transformer
        tr = Transformer.from_crs('EPSG:3844', 'EPSG:4326', always_xy=True)
        def to_wgs(E, N):
            lon, lat = tr.transform(E, N); return round(lat, 7), round(lon, 7)
    except Exception:
        tr = None
        cache = json.load(open(cache_path, encoding='utf-8')) if os.path.exists(cache_path) else {}
        def to_wgs(E, N):
            v = cache.get(f'{E:.2f},{N:.2f}'); return (v[0], v[1]) if v else (None, None)

    fise = {}
    for zona, path in (('N', a.fise_n), ('S', a.fise_s)):
        wb = openpyxl.load_workbook(path, data_only=True)
        for name in wb.sheetnames:
            iid = re.sub(r'\s*\(\d+\)\s*$', '', name).strip()
            fise[iid] = dict(parse_fisa(wb[name]), zona=zona, foaie=name, fisier=os.path.basename(path))
    print('fișe:', len(fise), 'probe lab:', sum(len(v) for v in lab.values()), 'SPT:', sum(len(v) for v in spt_all.values()), 'CPT:', len(tests))

    order = [b for b in sorted(bores_plan, key=lambda b: bores_plan[b]['grup'])] + list(STATII)
    investigatii = []; wgs_cache = {}
    for iid in order:
        f = fise.get(iid)
        if not f: print('! lipsă fișă', iid); continue
        lat, lon = to_wgs(f['x'], f['y']); wgs_cache[f"{f['x']:.2f},{f['y']:.2f}"] = [lat, lon]
        plan = bores_plan.get(iid); grp = plan['grup'] if plan else None
        my_cpt = [t for t in tests if t['turbina'] == iid]
        note = ['Data execuției nu este consemnată în fișa forajului.']
        dcpt = None
        if my_cpt and lat is not None:
            cl = [t for t in my_cpt if t['lat'] is not None]
            if cl:
                clat = sum(t['lat'] for t in cl) / len(cl); clon = sum(t['lon'] for t in cl) / len(cl)
                dcpt = dist(lat, lon, clat, clon)
                if dcpt > 60: note.append(f'Centrul grupului de CPTu este la ~{dcpt:.0f} m de coordonatele forajului din fișă – de verificat poziția forajului / a CPT-urilor.')
        if plan and lat is not None:
            dp = dist(lat, lon, plan['lat'], plan['lon'])
            if dp > 30: note.append(f'Punctul proiectat (plan v3) este la ~{dp:.0f} m de coordonatele din fișă.')
        allw = ' '.join(w for _, w in f['water'])
        m = re.search(r'NA\s*([\d.,]+)', allw); NH = fnum(m.group(1)) if m else None
        apa = f'NA = {NH:.1f} m'.replace('.', ',') if NH is not None else ('fără apă' if 'FĂRĂ' in allw.upper() or not f['water'] else allw)
        probe_lab = lab.get(iid, [])
        spt = sorted(spt_all.get(iid) or f['spt'], key=lambda s: s['de'])
        poze, fise_img = [], []
        if a.poze and os.path.isdir(os.path.join(a.poze, iid)):
            print('poze', iid); fise_img, poze = process_photos(os.path.join(a.poze, iid), os.path.join(a.out, 'photos', iid), f'photos/{iid}', iid)
        st = STATII.get(iid)
        investigatii.append({
            'id': iid, 'id_fisa': f['foaie'], 'tip': 'foraj', 'zona': f['zona'], 'zona_nume': ZONE_NUME[f['zona']],
            'turbina': None if st else iid, 'grup': grp, 'amplasare': st[0] if st else f'Turbina {iid}',
            'categorie_kml': 'Foraj geotehnic + SPT' + (' – stație electrică' if st else ' – fundație turbină'),
            'eticheta': f'Foraj geotehnic {iid}' if not st else f'Foraj geotehnic {iid} – {st[0]}',
            'data': None, 'nota_data': ' '.join(note),
            'adancime': f['adancime'], 'adancime_proiectata': None if st else ADANCIME_PROIECTATA,
            'apa': apa, 'NH': NH, 'NH_24h': None, 'IN': None, 'note_apa': [w for _, w in f['water']],
            'cota': f['cota'], 'stereo70': {'E': f['x'], 'N': f['y']}, 'lat': lat, 'lon': lon,
            'coord_sursa': 'fișa forajului (Stereo 70 → WGS84)', 'gps_dms': [],
            'proiectat': {'id': f"F{int(grp)}-{iid}", 'lat': plan['lat'], 'lon': plan['lon'], 'obs': 'plan v3 (D = 24 m)', 'adancime': '40 m'} if plan else None,
            'pietris': pietris.get(iid) if pietris.get(iid) not in (None, '-', '') else None,
            'straturi': f['straturi'],
            'probe': [{'nr': k + 1, 'cod': p['proba'], 'adancime': p['adancime'], 'tip': 'probă netulburată (US)' if p['netulburata'] else 'probă tulburată (S)', 'observatii': p['denumire'] or ''} for k, p in enumerate(probe_lab)],
            'lab': probe_lab, 'spt': spt,
            'cpt_ids': [t['id'] for t in my_cpt], 'dist_cpt': round(dcpt) if dcpt is not None else None,
            'fisa_foto': fise_img[0] if fise_img else None, 'fise_foto': fise_img, 'poze': poze,
        })
    if tr: json.dump(wgs_cache, open(cache_path, 'w', encoding='utf-8'), indent=0)

    # CPT proiectate, neexecutate
    exec_ids = {t['id'] for t in tests}
    cpt_neexec = [{'id': k, 'grup': v['grup'], 'turbina': next((b for b in bores_plan if bores_plan[b]['grup'] == v['grup']), None), 'lat': v['lat'], 'lon': v['lon']}
                  for k, v in cpts_plan.items() if k not in exec_ids]

    meteo = {}
    if a.meteo and os.path.exists(a.meteo):
        mj = json.load(open(a.meteo, encoding='utf-8')); d = mj.get('daily', {})
        for i, t in enumerate(d.get('time', [])): meteo[t] = {k: d[k][i] for k in d if k != 'time'}
        meteo['_meta'] = {'sursa': 'Open-Meteo (ERA5 / archive API)', 'lat': mj.get('latitude'), 'lon': mj.get('longitude'), 'elevatie_m': mj.get('elevation')}

    # stadiu pe zone
    stadiu = []
    for z in ('N', 'S'):
        inv = [i for i in investigatii if i['zona'] == z]; tz = [t for t in tests if t['zona'] == z]
        bp = [b for b in bores_plan if (int(bores_plan[b]['grup']) <= 14) == (z == 'N')]
        cp = [k for k, v in cpts_plan.items() if (int(v['grup']) <= 14) == (z == 'N')]
        stadiu.append({'zona': z, 'nume': ZONE_NUME[z],
                       'foraje': {'executate': len(inv), 'proiectate': len(bp) + sum(1 for s in STATII if fise.get(s, {}).get('zona') == z),
                                  'neexecutate': [b for b in bp if b not in {i['id'] for i in inv}]},
                       'cptu': {'executate': len(tz), 'proiectate': len(cp), 'neexecutate': sorted(k for k in cp if k not in exec_ids)},
                       'm_foraj': round(sum(i['adancime'] for i in inv), 1), 'm_cpt': round(sum(t['adancime'] for t in tz), 2),
                       'probe': sum(len(i['lab']) for i in inv), 'probe_us': sum(1 for i in inv for p in i['lab'] if p['netulburata']),
                       'spt': sum(len(i['spt']) for i in inv)})

    light = [{k: t[k] for k in ('id', 'tip', 'grup', 'nr', 'turbina', 'zona', 'data', 'adancime', 'lat', 'lon', 'stereo70', 'coord_sursa', 'nota', 'gwl', 'straturi_sbt')}
             | {'qc_med': t['sumar']['qc_med'], 'qc_max': t['sumar']['qc_max'], 'u2_max': t['sumar']['u2_max'],
                'benzi_1m': [{'de': b['de'], 'la': b['la'], 'qc_med': b['qc_med'], 'qc_max': b['qc_max']} for b in t['benzi_1m']]} for t in tests]
    M = cptj.get('meta', {})
    out = {
        'proiect': {
            'titlu': 'Investigații geotehnice – Parc eolian Green Labs, zona Tecuci',
            'proiect': 'Parc eolian Green Labs – zona Tecuci, jud. Galați',
            'beneficiar': 'S.C. GREEN LABS ADVERTISING S.R.L.', 'proiectant': 'Allied Engineers',
            'beneficiar_lucrare': 'Fundațiile turbinelor eoliene (fundații circulare, 400–500 m², Df ≈ 4 m) și ale stațiilor electrice',
            'amplasament': 'comunele Poiana, Țepu, Munteni, Buciumeni, Nicorești, Brăhășești, jud. Galați',
            'executant': 'SC BBCGEOTECHNIC SRL',
            'tip_lucrari': 'Foraje geotehnice cu prelevare de probe și SPT (40 m, în centrul fiecărei turbine), penetrări statice cu piezocon CPTu (3 per turbină, ≤ 30 m) și încercări de laborator',
            'perioada': {'de_la': None, 'pana_la': None},
            'perioada_cpt': M.get('perioada'),
            'generat': datetime.date.today().isoformat(),
        },
        'zone': ZONE_NUME, 'stadiu': stadiu,
        'investigatii': investigatii,
        'puncte_proiectate': [{'id': f"F{int(v['grup'])}-{b}", 'foraj': b, 'lat': v['lat'], 'lon': v['lon'], 'tip': 'Foraj geotehnic proiectat', 'obs': 'plan v3', 'adancime': '40 m'} for b, v in bores_plan.items()],
        'cpt_neexecutate': cpt_neexec,
        'cpt': {k: M.get(k) for k in ('nr', 'nr_cptu', 'ml', 'perioada', 'echipament', 'ipoteze', 'sbt', 'sbt_culori', 'dz')} | {'teste': light},
        'meteo': meteo,
    }
    os.makedirs(a.out, exist_ok=True)
    with open(os.path.join(a.out, 'data.json'), 'w', encoding='utf-8') as fh:
        json.dump(out, fh, ensure_ascii=False, separators=(',', ':'))
    print('scris data.json', len(investigatii), 'foraje,', sum(len(i['lab']) for i in investigatii), 'probe lab,', len(light), 'CPT,', len(cpt_neexec), 'CPT neexecutate',
          os.path.getsize(os.path.join(a.out, 'data.json')) // 1024, 'kB')
    for s in stadiu: print(' ', s)
    for i in investigatii:
        if len(i['nota_data']) > 60: print(' ', i['id'], i['nota_data'])


if __name__ == '__main__':
    main()
