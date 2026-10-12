#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Construiește cpt.json din fișierele Geo-Explorer (*.txt) ale penetrărilor statice CPTu
executate la Parcul eolian Green Labs – zona Tecuci, jud. Galați (mai–iunie 2026).

Surse:
  - 01_Raw data_FEX_CPeT-IT/CPT-<grup>.<n>_<turbina>.txt  (export Geo-Explorer 2.0: antet + tabel Depth/qc/fs/u2/Incl)
  - coordonate cpturi/cpt tecuci rev iulie 2026.kml       (poziții GPS teren, 54 puncte – iulie 2026)
  - 03_Planuri de situatie/CPTu_GreenLabs_72sondaje.kml   (pozițiile proiectate ale celor 72 CPTu)
  - Centralizator_laborator_GreenLabs.xlsx, foaia „Foraje” (coordonatele Stereo 70 ale forajelor – pentru grupuri)

Rulare:
  python3 scripts/build_cpt.py --txt "../01_Raw data_FEX_CPeT-IT" \
      --kml-gps "../coordonate cpturi/cpt tecuci rev iulie 2026.kml" \
      --kml-plan "../03_Planuri de situatie/CPTu_GreenLabs_72sondaje.kml" --out .

Derivate (Robertson 2009/2010, proceduri uzuale):
  Rf = fs / qc · 100 [%];  qt = qc + u2(1-a), a = 0.80 (piezocon)
  Ic = sqrt[(3.47 - log Qt)^2 + (log Fr + 1.22)^2], Qt = (qt-σv)/σ'v · (pa/σ'v)^n, n = f(Ic) iterativ
  γ estimat din Ic (Robertson & Cabal 2010); NA din foraje: AGE3 26,0 m, WTG50 24,0 m, în rest „fără apă”
  (nivel presupus sub adâncimea testului) – indicativ, nu înlocuiește prelucrarea din studiul geotehnic.
Seriile complete (pas 1 cm) sunt reduse la pas 5 cm (media pe intervale) în cpt.json; benzile de 1 m și
straturile SBT sunt calculate la rezoluție completă.
"""
import argparse, glob, html, json, math, os, re, datetime

A_NET = 0.80      # raport arii piezocon
GW = 9.81
PA = 100.0        # kPa
DZ_OUT = 0.05     # pasul seriilor scrise în cpt.json
GWL_DEFAULT = 60.0  # m – „fără apă” în foraje: nivel presupus sub adâncimea testului
GWL = {'AGE3': 26.0, 'WTG50': 24.0}  # NA măsurat în foraje (fișe)

ZONA = {'N': 'Brăhășești', 'S': 'Nicorești–Munteni'}
# grup CPT -> turbină / foraj (din numele fișierelor și Centralizator_CPTu.xlsx); zona N = grupurile 01–14
GRUP_ZONA = lambda g: 'N' if int(g) <= 14 else 'S'

SBT = {1: 'sensibil, fin', 2: 'organic / turbă', 3: 'argilă – argilă prăfoasă', 4: 'praf argilos – argilă prăfoasă',
       5: 'nisip prăfos – praf nisipos', 6: 'nisip – nisip prăfos', 7: 'nisip îndesat – nisip cu pietriș',
       8: 'nisip foarte îndesat / cimentat', 9: 'fin, foarte rigid (supraconsolidat)'}
SBT_COL = {1: '#B5B5B5', 2: '#8B6B4E', 3: '#A8814D', 4: '#C9A46B', 5: '#E4C27C', 6: '#F3D36B', 7: '#F0B35B', 8: '#D98F3E', 9: '#9C8C78'}


def ic_zone(ic):
    if ic is None: return 0
    if ic > 3.6: return 2
    if ic > 2.95: return 3
    if ic > 2.6: return 4
    if ic > 2.05: return 5
    if ic > 1.31: return 6
    return 7


def parse_txt(path):
    lines = open(path, encoding='latin-1').read().splitlines()
    hdr, di = {}, None
    for i, l in enumerate(lines):
        if l.replace('"', '').strip().startswith('Depth'):
            di = i; break
        m = re.match(r'([A-Za-z .0-9]+?)\s*:\s*(.*)', l)
        if m: hdr[m.group(1).strip()] = m.group(2).strip()
    end = next((re.search(r'End of Test\s*:\s*(\S+)', l).group(1) for l in lines if 'End of Test' in l), None)
    z, qc, fs, u2, inc = [], [], [], [], []
    for l in lines[di + 3:]:
        c = [x.strip() for x in l.replace('"', '').split('\t')]
        if len(c) < 5 or not c[0]: continue
        try:
            zi, q, f = float(c[0]), float(c[1]), float(c[2])
        except ValueError:
            continue
        if z and zi <= z[-1]: continue   # citiri repetate / retrageri
        z.append(zi); qc.append(q); fs.append(f)
        u2.append(None if c[3] in ('Disabled', '') else float(c[3]))
        try:
            inc.append(math.hypot(float(c[4]), float(c[5])))
        except ValueError:
            inc.append(None)
    has_u = any(v is not None for v in u2)
    return hdr, z, qc, fs, (u2 if has_u else None), inc, end


def derive(z, qc, fs, u2, gwl):
    """Rf, Ic, γ, SBT pe fiecare rând (Robertson 2009, γ din Ic – Robertson & Cabal 2010)."""
    n = len(z)
    rf, ic, zone = [None] * n, [None] * n, [0] * n
    sv = 0.0; zprev = 0.0; gam = 18.0
    for i in range(n):
        qci = max(qc[i], 0.01) * 1000.0  # kPa
        fsi = max(fs[i], 0.0)
        qt = qci + (u2[i] * (1 - A_NET) if (u2 and u2[i] is not None) else 0.0)
        if i > 0 and ic[i - 1] is not None:
            rf_prev = max(rf[i - 1], 0.01)
            gam = GW * (0.27 * math.log10(rf_prev) + 0.36 * math.log10(qt / PA) + 1.236)
            gam = min(max(gam, 15.0), 22.0)
        dz = z[i] - zprev; zprev = z[i]
        sv += gam * dz
        u0 = GW * max(z[i] - gwl, 0.0)
        svp = max(sv - u0, 1.0)
        rfi = fsi / qci * 100.0
        rf[i] = rfi
        if z[i] < 0.05:
            ic[i] = None; continue
        fr = max(fsi / max(qt - sv, 1.0) * 100.0, 0.01)
        nn = 1.0; ici = None
        for _ in range(8):
            Q = max((qt - sv) / PA * (PA / svp) ** nn, 0.01)
            ici = math.sqrt((3.47 - math.log10(Q)) ** 2 + (math.log10(fr) + 1.22) ** 2)
            n_new = min(0.381 * ici + 0.05 * (svp / PA) - 0.15, 1.0)
            if abs(n_new - nn) < 0.01: break
            nn = n_new
        ic[i] = ici; zone[i] = ic_zone(ici)
    return rf, ic, zone


def layers_from_zone(z, zone, min_th=0.40):
    """Zone SBT contigue, apoi fuzionarea straturilor subțiri cu vecinul mai gros."""
    segs = []
    for zi, zo in zip(z, zone):
        if zo == 0: continue
        if segs and segs[-1]['zona'] == zo:
            segs[-1]['la'] = zi
        else:
            segs.append({'de': segs[-1]['la'] if segs else 0.0, 'la': zi, 'zona': zo})
    changed = True
    while changed and len(segs) > 1:
        changed = False
        for k, s in enumerate(segs):
            if s['la'] - s['de'] < min_th:
                nb = []
                if k > 0: nb.append(k - 1)
                if k < len(segs) - 1: nb.append(k + 1)
                j = max(nb, key=lambda q: segs[q]['la'] - segs[q]['de'])
                lo, hi = (j, k) if j < k else (k, j)
                segs[lo]['la'] = segs[hi]['la']; segs[lo]['zona'] = segs[j]['zona']
                del segs[hi]; changed = True; break
    out = []
    for s in segs:
        if out and out[-1]['zona'] == s['zona']: out[-1]['la'] = s['la']
        else: out.append(dict(s))
    for s in out:
        s['de'] = round(s['de'], 2); s['la'] = round(s['la'], 2); s['sbt'] = SBT[s['zona']]; s['culoare'] = SBT_COL[s['zona']]
    return out


def stats(z, qc, fs, rf, ic, de, la):
    idx = [i for i in range(len(z)) if de <= z[i] < la]
    if not idx: return None
    q = [qc[i] for i in idx]; f = [fs[i] for i in idx]; r = [rf[i] for i in idx]; c = [ic[i] for i in idx if ic[i] is not None]
    return {'de': de, 'la': round(la, 2), 'qc_med': round(sum(q) / len(q), 2), 'qc_min': round(min(q), 2), 'qc_max': round(max(q), 2),
            'fs_med': round(sum(f) / len(f), 1), 'Rf_med': round(sum(r) / len(r), 2),
            'Ic_med': round(sum(c) / len(c), 2) if c else None}


def decimate(z, series, dz=DZ_OUT):
    """Media pe intervale de dz (serie None-safe); returnează z_out și listele reduse."""
    nb = int(math.ceil(z[-1] / dz + 1e-9))
    zo = [round((k + 1) * dz, 2) for k in range(nb)]
    out = [[None] * nb for _ in series]
    buckets = [[[] for _ in range(nb)] for _ in series]
    for i, zi in enumerate(z):
        k = min(nb - 1, max(0, int(math.ceil(zi / dz - 1e-9)) - 1))
        for s, ser in enumerate(series):
            if ser is not None and ser[i] is not None: buckets[s][k].append(ser[i])
    for s in range(len(series)):
        if series[s] is None: out[s] = None; continue
        for k in range(nb):
            b = buckets[s][k]
            out[s][k] = (sum(b) / len(b)) if b else None
    return zo, out


def norm_date(s):
    m = re.match(r'(\d{2})-(\d{2})-(\d{4})', s or '')
    return f'{m.group(3)}-{m.group(2)}-{m.group(1)}' if m else None


def read_kml(path):
    s = open(path, encoding='utf-8').read(); out = {}
    for p in re.findall(r'<Placemark>(.*?)</Placemark>', s, re.S):
        n = html.unescape(re.search(r'<name>(.*?)</name>', p, re.S).group(1).strip())
        c = re.search(r'<coordinates>(.*?)</coordinates>', p, re.S)
        if not c: continue
        x = c.group(1).split()[0].split(',')
        out[n] = (round(float(x[1]), 7), round(float(x[0]), 7))
    return out


def dist(a, b):
    R = 6371000; t = math.pi / 180; dl = (b[0] - a[0]) * t; dn = (b[1] - a[1]) * t
    h = math.sin(dl / 2) ** 2 + math.cos(a[0] * t) * math.cos(b[0] * t) * math.sin(dn / 2) ** 2
    return 2 * R * math.asin(math.sqrt(h))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--txt', required=True); ap.add_argument('--kml-gps', required=True); ap.add_argument('--kml-plan', required=True)
    ap.add_argument('--out', required=True)
    a = ap.parse_args()
    gps = read_kml(a.kml_gps)     # 'CPT-01.1' -> (lat, lon)
    plan = read_kml(a.kml_plan)   # 'CPT1.1'   -> (lat, lon)
    try:
        from pyproj import Transformer
        to_st = Transformer.from_crs('EPSG:4326', 'EPSG:3844', always_xy=True)
    except Exception:
        to_st = None

    raw = []
    for f in sorted(glob.glob(os.path.join(a.txt, 'CPT-*.txt'))):
        m = re.match(r'CPT-(\d+)\.(\d)([a-z]?)_([A-Za-z0-9]+)\.txt$', os.path.basename(f))
        if not m: print('! fișier ignorat', f); continue
        grp, nr, suf, turb = m.group(1), m.group(2), m.group(3), m.group(4)
        raw.append((grp, nr, suf, turb, f))

    # deplasarea medie GPS – proiectat pe grup (pentru testele fără GPS dintr-un grup măsurat parțial)
    shift = {}
    for grp, nr, suf, turb, f in raw:
        gid, pid = f'CPT-{grp}.{nr}', f'CPT{int(grp)}.{nr}'
        if gid in gps and pid in plan and dist(gps[gid], plan[pid]) < 600:
            shift.setdefault(grp, []).append((gps[gid][0] - plan[pid][0], gps[gid][1] - plan[pid][1]))

    tests = []
    for grp, nr, suf, turb, f in raw:
        fid = f'CPT-{grp}.{nr}'; pid = f'CPT{int(grp)}.{nr}'
        hdr, z, qc, fs, u2, inc, end = parse_txt(f)
        gwl = GWL.get(turb, GWL_DEFAULT)
        rf, ic, zone = derive(z, qc, fs, u2, gwl)
        note = []
        if suf: note.append(f'Test reluat (fișier 12-{grp}{nr}{suf}; prima încercare abandonată).')
        depth = z[-1]
        if depth < 10: note.append(f'Test oprit la {depth:.2f} m (refuz la penetrare – pietriș / nisip îndesat, conform fișei forajului {turb}).'.replace('.', ',', 1))
        # poziție: GPS teren (KML iulie 2026) > proiectat + deplasarea grupului > proiectat
        lat = lon = None; src = ''
        if fid in gps:
            lat, lon = gps[fid]
            if pid in plan and dist(gps[fid], plan[pid]) > 600:
                lat, lon = plan[pid]; src = 'poziție proiectată (GPS teren eronat, ~%d m de plan)' % dist(gps[fid], plan[pid])
                note.append(f'Poziția GPS din KML-ul de teren (iulie 2026) este la ~{dist(gps[fid], plan[pid]):.0f} m de punctul proiectat (eroare de transcriere); s-a reținut poziția proiectată.')
            else:
                src = 'GPS teren (KML iulie 2026)'
                if pid in plan and dist(gps[fid], plan[pid]) > 60:
                    note.append(f'Executat la ~{dist(gps[fid], plan[pid]):.0f} m de punctul proiectat (poziție GPS teren).')
        elif pid in plan:
            lat, lon = plan[pid]
            if grp in shift and shift[grp]:
                dl = sum(s[0] for s in shift[grp]) / len(shift[grp]); dn = sum(s[1] for s in shift[grp]) / len(shift[grp])
                lat, lon = round(lat + dl, 7), round(lon + dn, 7); src = 'poziție proiectată, deplasată ca grupul (fără GPS)'
                note.append('Fără poziție GPS în KML-ul de teren; punctul proiectat a fost deplasat cu media abaterii GPS a celorlalte teste din grup.')
            else:
                src = 'poziție proiectată (fără GPS)'
        st = None
        if to_st and lat is not None:
            E, N = to_st.transform(lon, lat); st = {'E': round(E, 2), 'N': round(N, 2)}
        band = [stats(z, qc, fs, rf, ic, d, min(d + 1.0, depth + 1e-9)) for d in range(0, int(math.ceil(depth)))]
        band = [b for b in band if b]
        allq = qc[5:] if len(qc) > 10 else qc
        zo, (qc_o, fs_o, u2_o, rf_o, ic_o) = decimate(z, [qc, fs, u2, rf, ic])
        tests.append({
            'id': fid, 'tip': 'CPTu' if u2 else 'CPT', 'grup': grp, 'nr': int(nr), 'turbina': turb, 'zona': GRUP_ZONA(grp),
            'fisier': os.path.basename(f), 'test_nr': '12-' + (hdr.get('TestNumber') or ''),
            'con': hdr.get('ConeNumber'), 'con_tip': 'piezocon (con electric cu filtru u2)' if u2 else 'con electric',
            'data': norm_date(hdr.get('Date')), 'ora_start': hdr.get('Time Start'), 'ora_final': end, 'operator': hdr.get('Operator'),
            'adancime': round(depth, 2), 'pre_drill': float(hdr.get('Pre Drill') or 0),
            'lat': lat, 'lon': lon, 'stereo70': st, 'coord_sursa': src, 'nota': ' '.join(note) or None,
            'gwl': gwl if gwl < 50 else None,
            'sumar': {'qc_med': round(sum(allq) / len(allq), 2), 'qc_max': round(max(allq), 2), 'qc_min': round(min(allq), 2),
                      'fs_med': round(sum(fs[5:]) / len(fs[5:]), 1) if len(fs) > 10 else round(sum(fs) / len(fs), 1),
                      'Rf_med': round(sum(rf[5:]) / len(rf[5:]), 2) if len(rf) > 10 else round(sum(rf) / len(rf), 2),
                      'u2_max': round(max(v for v in u2 if v is not None), 1) if u2 else None,
                      'incl_max': round(max(v for v in inc if v is not None), 1) if any(v is not None for v in inc) else None,
                      'n_puncte': len(z)},
            'straturi_sbt': layers_from_zone(z, zone),
            'benzi_1m': band,
            'dz': DZ_OUT, 'z0': zo[0],
            'z': zo,
            'qc': [None if v is None else round(v, 2) for v in qc_o], 'fs': [None if v is None else round(v, 1) for v in fs_o],
            'u2': ([None if v is None else round(v, 1) for v in u2_o] if u2_o else None),
            'Rf': [None if v is None else round(v, 2) for v in rf_o], 'Ic': [None if v is None else round(v, 2) for v in ic_o],
        })
        print(fid, turb, tests[-1]['data'], depth, 'qc_med', tests[-1]['sumar']['qc_med'], 'straturi', len(tests[-1]['straturi_sbt']), '|', src)
    tests.sort(key=lambda t: (int(t['grup']), t['nr']))
    out = {
        'meta': {'generat': datetime.date.today().isoformat(), 'nr': len(tests),
                 'nr_cptu': sum(1 for t in tests if t['tip'] == 'CPTu'),
                 'ml': round(sum(t['adancime'] for t in tests), 2),
                 'perioada': {'de_la': min(t['data'] for t in tests), 'pana_la': max(t['data'] for t in tests)},
                 'echipament': 'Geo-Explorer v2.0 (Geomil); piezocon C15-CFIP.2194 (15 cm²)',
                 'ipoteze': f'Ic după Robertson (2009), γ estimat din Ic (Robertson & Cabal 2010), a = {A_NET} pentru piezocon; '
                            f'apă subterană din foraje: AGE3 NA 26,0 m, WTG50 NA 24,0 m, în rest „fără apă” (nivel presupus sub adâncimea testului). '
                            f'Interpretare indicativă – nu înlocuiește prelucrarea din studiul geotehnic.',
                 'dz': DZ_OUT, 'sbt': SBT, 'sbt_culori': SBT_COL, 'zone': ZONA},
        'teste': tests,
    }
    os.makedirs(a.out, exist_ok=True)
    with open(os.path.join(a.out, 'cpt.json'), 'w', encoding='utf-8') as fh:
        json.dump(out, fh, ensure_ascii=False, separators=(',', ':'))
    print('scris cpt.json', len(tests), 'teste', os.path.getsize(os.path.join(a.out, 'cpt.json')) // 1024, 'kB')


if __name__ == '__main__':
    main()
