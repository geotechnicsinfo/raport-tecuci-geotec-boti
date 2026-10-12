# Investigații de teren – Parc eolian Green Labs, zona Tecuci (jud. Galați)

Aplicație web statică (fără backend) pentru raportarea investigațiilor geotehnice de teren executate pentru
fundațiile turbinelor eoliene și ale stațiilor electrice din Parcul eolian Green Labs (comunele Poiana, Țepu,
Munteni, Buciumeni, Nicorești, Brăhășești), beneficiar S.C. GREEN LABS ADVERTISING S.R.L.:

- **foraje geotehnice cu SPT** – 26 foraje (24 turbine × 40 m + 2 stații electrice × 12–15 m), zona N (Brăhășești, 15)
  și zona S (Nicorești–Munteni, 11); 367 probe încercate în laborator (65 netulburate), 316 încercări SPT;
- **penetrări statice cu piezocon CPTu** – 67 teste (din 72 proiectate; 3 per turbină), 07.05–22.06.2026, 1 673 m;
- **încercări de laborator** – granulometrie, limite Atterberg, caracteristici de stare, edometru (inclusiv i<sub>m3</sub> pe loessoide), forfecare.

Pentru fiecare foraj: stratificația transcrisă cu coloană litologică, profilul de plasticitate (w, w<sub>P</sub>–w<sub>L</sub>, I<sub>C</sub>),
profilul N<sub>SPT</sub>, q<sub>c</sub> + SBT ale CPTu-ului turbinei la aceeași scară de adâncime, tabelul rezultatelor de laborator,
poziția în diagrama Casagrande, apa subterană, cota RNMN, Stereo 70 → WGS84, intervalele cu pietriș, mini-hartă.
Pentru fiecare CPTu: q<sub>c</sub>, f<sub>s</sub>, R<sub>f</sub>, u<sub>2</sub>, I<sub>c</sub> cu straturile SBT (Robertson), benzi de 1 m,
coloana litologică a forajului turbinei, meteo în ziua execuției, mini-hartă.

Plus: intro 3D (bloc de teren EU-DEM 25 m, ~18 km, forajele și tijele CPTu „extrase” în ordinea execuției, CPTu-urile
desfășurate schematic în jurul forajului), hartă interactivă, stadiu de execuție pe zone, laborator (Casagrande + centralizator + CSV),
calendar + meteo, centralizatoare foraje / CPTu / SPT + CSV.

## Structura

```
index.html            aplicația (HTML + CSS + JS, un singur fișier)
intro3d.js            intro 3D (Three.js r128)
data.json             foraje + laborator + SPT + sumar CPTu + stadiu + meteo (generat)
cpt.json              datele complete CPTu, pas 5 cm (medii pe interval; generat, ~1,3 MB, încărcat la cerere)
terrain.json          grilă de cote EU-DEM 25 m (28×28, OpenTopoData) pentru intro-ul 3D
photos/<ID>/          poze de teren (opțional; nu există deocamdată – galeria se ascunde singură)
scripts/build_cpt.py  parser Geo-Explorer -> cpt.json (Rf, Ic, SBT, benzi de 1 m, poziții)
scripts/build_data.py generatorul data.json (fișe + centralizator laborator + plan + cpt.json + meteo)
scripts/intervale_pietris.csv  intervalele cu pietriș din tabelul executantului forajelor (PDF)
scripts/foraje_wgs84.json      cache Stereo 70 -> WGS84 (pentru rulare fără pyproj)
scripts/meteo.json    răspunsul Open-Meteo (archive) pentru 05.05–24.06.2026
```

## Surse de date (Google Drive office.geotehnica, `Work\2026\Geo Tech\cpt Tecuci`)

- Fișe foraje (formatate, o foaie per foraj, cu laborator și SPT): `08_input studiu geo\Parc elian_zona N_Brahasesti _fise foraje +lab.xlsx`
  și `…zona S_Nicoresti-Munteni _fise foraje +lab.xlsx` (versiunile din 05.07.2026; cele din `02_Fise de foraj` diferă doar prin
  3 descrieri la WTG22/WTG23).
- Centralizator laborator: `08_input studiu geo\Centralizator_laborator_GreenLabs.xlsx` (foile „Probe laborator”, „SPT”, „Foraje”).
- CPTu: `01_Raw data_FEX_CPeT-IT\CPT-<grup>.<nr>_<turbina>.txt` (export Geo-Explorer 2.0, pas 1 cm).
- Poziții CPTu: `coordonate cpturi\cpt tecuci rev iulie 2026.kml` (GPS teren, 54 puncte) și
  `03_Planuri de situatie\CPTu_GreenLabs_72sondaje.kml` (proiectate); foraje: `Plan_foraje_CPT_GreenLabs_v3_D24m.kml` (plan v3).
- Intervale cu pietriș: `02_Fise de foraj\Eolian Green Labs (coordonate foraje+ intervale pietris) (1).pdf`.

## Regenerarea datelor

```bash
cd raport-investigatii-tecuci
python3 scripts/build_cpt.py --txt "../01_Raw data_FEX_CPeT-IT" \
  --kml-gps "../coordonate cpturi/cpt tecuci rev iulie 2026.kml" \
  --kml-plan "../03_Planuri de situatie/CPTu_GreenLabs_72sondaje.kml" --out .
python3 scripts/build_data.py \
  --fise-n "../08_input studiu geo/Parc elian_zona N_Brahasesti _fise foraje +lab.xlsx" \
  --fise-s "../08_input studiu geo/Parc elian_zona S_Nicoresti-Munteni _fise foraje +lab.xlsx" \
  --lab "../08_input studiu geo/Centralizator_laborator_GreenLabs.xlsx" \
  --kml-plan "../03_Planuri de situatie/Plan_foraje_CPT_GreenLabs_v3_D24m.kml" \
  --cpt cpt.json --meteo scripts/meteo.json --poze "../poze" --out .
```

Necesită `openpyxl` (+ `Pillow` pentru poze, `pyproj` pentru conversia Stereo 70 → WGS84; fără pyproj se folosește
cache-ul `scripts/foraje_wgs84.json`). Pozele: folder `poze/<ID>/` (fișa manuscrisă cu „fisa” în nume).
Zile noi de meteo: Open-Meteo archive, `latitude=45.96&longitude=27.33`, aceleași variabile `daily`, în `scripts/meteo.json`.

## Observații asupra datelor

- Fișele forajelor nu conțin data execuției – toate forajele apar cu „dată necompletată” (fără meteo); în intro-ul 3D
  forajul este extras imediat după CPTu-urile turbinei sale.
- Coordonatele forajelor sunt cele din antetul fișelor (Stereo 70; „x” = est, „y” = nord). Pentru **B1, B2, AGE1** punctul proiectat
  (plan v3) și CPTu-urile executate sunt la ~104 m de coordonatele din fișă; pentru **AGE3 (~236 m), WTG52 (~352 m), WTG45 (~255 m),
  WTG57 (~119 m), WTG50 (~99 m), WTG23 (~91 m)** CPTu-urile (GPS teren) sunt la distanță de foraj – de verificat (notă pe fișa fiecărui foraj).
- Poziții CPTu: GPS teren (KML iulie 2026) pentru 53 teste; CPT-06.1 are GPS eronat (~706 m) → poziție proiectată; grupurile 19, 20, 22, 23
  (fără GPS) → proiectate; CPT-21.1 / 21.3 → proiectate, deplasate ca CPT-21.2.
- CPTu neexecutate față de plan: CPT-08.2, 08.3 (WTG23 – doar 08.1, executat 22.06.2026) și CPT-10.1–10.3 (WTG17).
  Teste oprite prin refuz: WTG22 (1,46 / 4,53 / 6,59 m), AGE2 (3,4–4,3 m); CPT-04.1 = test reluat (12-041d).
- I<sub>c</sub>/SBT: Robertson (2009), γ din I<sub>c</sub> (Robertson & Cabal 2010), a = 0,80; NA din foraje numai la AGE3 (26,0 m) și WTG50 (24,0 m),
  în rest „fără apă” (nivel presupus sub adâncimea testului) – indicativ.
- Intro 3D: relief ×5, investigații ×22, CPTu-urile fiecărei turbine desfășurate schematic pe un cerc de 230 m în jurul forajului.

## Rulare locală / publicare

```bash
python -m http.server 8000     # apoi http://localhost:8000
```

Publicare: repo GitHub `geotechnicsinfo/raport-tecuci-geotec-boti` → https://geotechnicsinfo.github.io/raport-tecuci-geotec-boti/, Settings → Pages → Source: *GitHub Actions*;
workflow-ul `.github/workflows/pages.yml` publică la fiecare push pe `main`.
