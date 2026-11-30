"""
05_page_web.py - Version web interactive du tableau de bord (GitHub Pages).

Entrées : output/maternite_propre.csv, dashboard_maternite.xlsx (table des seuils de l'onglet Parametres)
Sortie  : docs/index.html (page autonome : données intégrées, Chart.js chargé depuis cdnjs)

Les indicateurs sont recalculés dans le navigateur avec les mêmes définitions
que l'onglet Calculs du classeur. Les seuils sont lus dans le classeur pour
rester identiques à la version Excel.

Usage : python scripts/05_page_web.py
"""
import json
from pathlib import Path

import openpyxl
import pandas as pd

RACINE = Path(__file__).resolve().parents[1]
df = pd.read_csv(RACINE / "output" / "maternite_propre.csv", sep=";", encoding="utf-8-sig",
                 dtype={"annee_cpn1": str})

DISTRICTS = sorted(df["district"].unique())
ANNEES = sorted(df["annee_cpn1"].unique())
TRANCHES = ["<18 ans", "18-24 ans", "25-34 ans", "35 ans et +"]
LIEUX = ["Formation sanitaire", "Domicile", "En route"]
COMPLICATIONS = df.loc[df["complication"] != "Aucune", "complication"].value_counts().index.tolist()


def tri(s: pd.Series, oui: str, non: str) -> list[int]:
    """1 = oui, 0 = non, -1 = exclu du dénominateur."""
    return [1 if v == oui else 0 if v == non else -1 for v in s]


data = {
    "d": [DISTRICTS.index(v) for v in df["district"]],
    "y": [ANNEES.index(v) for v in df["annee_cpn1"]],
    "a": [TRANCHES.index(v) for v in df["tranche_age"]],
    "m": df["mois_cpn1"].astype(int).tolist(),
    "t1": (df["cpn1_trimestre"] == "1er trimestre").astype(int).tolist(),
    "c4": (df["cpn4_plus"] == "oui").astype(int).tolist(),
    "tp": (df["doses_tpi"] >= 3).astype(int).tolist(),
    "l": [LIEUX.index(v) for v in df["lieu_accouchement"]],
    "ce": (df["mode_accouchement"] == "Césarienne").astype(int).tolist(),
    "dm": (df["deces_maternel"] == "oui").astype(int).tolist(),
    "nv": (df["naissance_vivante"] == "oui").astype(int).tolist(),
    "mn": (df["mort_ne"] == "oui").astype(int).tolist(),
    "fp": tri(df["faible_poids_naissance"], "oui", "non"),
    "cp": tri(df["cpon_48h"], "oui", "non"),
    "pf": [-1 if v == "Sans objet" else 0 if v == "Aucune" else 1 for v in df["pf_post_partum"]],
    "nn": tri(df["deces_neonatal_7j"], "oui", "non"),
    "nc": df["nombre_cpn"].astype(int).tolist(),
    "cx": [COMPLICATIONS.index(v) if v in COMPLICATIONS else -1 for v in df["complication"]],
}

ws = openpyxl.load_workbook(RACINE / "dashboard_maternite.xlsx")["Parametres"]
seuils = {}
for lab, code, sens, vert, rouge in ws.iter_rows(min_row=12, max_row=22, min_col=2, max_col=6, values_only=True):
    seuils[code] = {"label": lab, "sens": sens, "vert": vert, "rouge": rouge}

meta = {"districts": DISTRICTS, "annees": ANNEES, "tranches": TRANCHES, "lieux": LIEUX,
        "complications": COMPLICATIONS, "seuils": seuils}

HTML = """<!doctype html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Santé maternelle et néonatale</title>
<meta name="description" content="Tableau de bord interactif de suivi des grossesses (données fictives).">
<style>
:root{--bleu:#1F3B57;--bleu-clair:#DCE6F0;--gris:#595959;--gris-clair:#F2F2F2;--gris-txt:#7F7F7F;--bord:#D9D9D9;--fond:#FFFFFF;
--ok-bg:#D5E8D4;--ok-fg:#1E5631;--mid-bg:#FCE4C4;--mid-fg:#7A4A00;--ko-bg:#F6D0CF;--ko-fg:#8B1A1A}
*{box-sizing:border-box}
body{margin:0;background:var(--fond);color:#222;font-family:Arial,Helvetica,sans-serif;font-size:14px}
.wrap{max-width:1180px;margin:0 auto;padding:16px}
header{background:var(--bleu);color:#fff;padding:14px 18px}
header h1{margin:0;font-size:22px}
header p{margin:4px 0 0;font-size:13px;color:#DCE6F0}
.filtres{display:flex;flex-wrap:wrap;gap:12px 24px;align-items:end;background:var(--bleu-clair);padding:12px 18px}
.filtres label{display:flex;flex-direction:column;font-size:12px;color:var(--gris);font-weight:bold;gap:4px}
.filtres select{font:inherit;font-weight:normal;padding:6px 8px;min-width:150px;border:1px solid #9FB3C8;border-radius:3px;background:#fff;color:#222}
.filtres button{font:inherit;padding:6px 12px;border:1px solid var(--bleu);background:#fff;color:var(--bleu);border-radius:3px;cursor:pointer}
.filtres .eff{margin-left:auto;font-size:13px;color:var(--gris)}
.cartes{display:grid;grid-template-columns:repeat(6,1fr);gap:10px;margin:14px 0}
.carte{background:var(--gris-clair);text-align:center;display:flex;flex-direction:column}
.carte h2{font-size:12px;color:var(--gris);margin:0;padding:8px 6px 6px;min-height:44px;display:flex;align-items:center;justify-content:center}
.carte .v{font-size:26px;font-weight:bold;color:var(--bleu);padding:8px 4px 2px}
.carte .s{font-size:12px;font-weight:bold;padding:0 4px 8px;color:var(--gris);min-height:22px}
.carte .c{font-size:11px;color:var(--gris-txt);background:var(--gris-clair);padding:5px 4px;border-top:1px solid #fff}
.carte .zone{flex:1}
.Atteint .zone{background:var(--ok-bg)}.Atteint .v,.Atteint .s{color:var(--ok-fg)}
.Intermédiaire .zone{background:var(--mid-bg)}.Intermédiaire .v,.Intermédiaire .s{color:var(--mid-fg)}
.Insuffisant .zone{background:var(--ko-bg)}.Insuffisant .v,.Insuffisant .s{color:var(--ko-fg)}
.info{font-size:12px;color:var(--gris);font-style:italic;margin:0 0 14px}
.graphes{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.graphe{border:1px solid var(--bord);padding:10px 12px}
.graphe h3{margin:0 0 6px;font-size:14px;color:var(--bleu);text-align:center}
.graphe .note{font-size:11px;color:var(--gris-txt);text-align:center;margin:0 0 4px}
.cv{position:relative;height:280px}
footer{font-size:12px;color:var(--gris-txt);margin:18px 0 8px;line-height:1.5}
footer a{color:var(--bleu)}
@media (max-width:900px){.cartes{grid-template-columns:repeat(3,1fr)}.graphes{grid-template-columns:1fr}}
@media (max-width:520px){.cartes{grid-template-columns:repeat(2,1fr)}.filtres select{min-width:0;width:100%}.filtres label{flex:1 1 100%}.filtres .eff{margin-left:0}header h1{font-size:18px}}
</style>
</head>
<body>
<header><div class="wrap" style="padding:0">
<h1>Santé maternelle et néonatale : suivi des grossesses</h1>
<p>4 500 femmes suivies de la première consultation prénatale (2024-2025) au post-partum, 6 districts. Données fictives.</p>
</div></header>
<div class="filtres"><div class="wrap" style="padding:0;display:flex;flex-wrap:wrap;gap:12px 24px;align-items:end;width:100%">
<label>District<select id="f-d"></select></label>
<label>Année de cohorte (CPN1)<select id="f-y"></select></label>
<label>Tranche d'âge<select id="f-a"></select></label>
<button id="raz" type="button">Réinitialiser</button>
<span class="eff" id="eff"></span>
</div></div>
<main class="wrap">
<section class="cartes" id="cartes"></section>
<p class="info" id="best"></p>
<section class="graphes">
<div class="graphe"><h3>CPN1 au 1er trimestre par mois</h3><p class="note">Filtres district et âge appliqués, 2024 et 2025 comparés</p><div class="cv"><canvas id="g-mois"></canvas></div></div>
<div class="graphe"><h3>Comparaison des districts</h3><p class="note">Filtres année et âge appliqués</p><div class="cv"><canvas id="g-dist"></canvas></div></div>
<div class="graphe"><h3>Complications obstétricales (% des accouchements)</h3><p class="note">Tous filtres appliqués</p><div class="cv"><canvas id="g-comp"></canvas></div></div>
<div class="graphe"><h3>Lieu d'accouchement selon le nombre de CPN</h3><p class="note">Tous filtres appliqués</p><div class="cv"><canvas id="g-lieu"></canvas></div></div>
</section>
<footer>
Source : enquête KoboToolbox 2024-2025 (données fictives). Les seuils de couleur et les définitions sont ceux du classeur Excel (onglets Parametres et Notes).
Avec des filtres, la mortalité maternelle peut reposer sur très peu de décès : à lire avec prudence.<br>
<a href="https://github.com/ismaelkodjo/dashboard-sante-maternelle">Code et méthode sur GitHub</a> |
<a href="https://github.com/ismaelkodjo/dashboard-sante-maternelle/raw/main/dashboard_maternite.xlsx">Télécharger le classeur Excel</a>
</footer>
</main>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<script>
const D = __DATA__;
const M = __META__;
const N = D.d.length;
const PALETTE = ["#1F3B57", "#5B8DB8", "#B0B7BF", "#C98B2B"];
const CARTES = [
 ["CPN1T1","CPN1 au 1er trimestre","pct"],["CPN4","CPN4+ (au moins 4 CPN)","pct"],["TPI3","TPI3+ (3 doses SP ou plus)","pct"],
 ["ACCFS","Accouchements en formation sanitaire","pct"],["CES","Taux de césarienne","pct"],["RMM","Mortalité maternelle (/100 000 NV)","rmm"],
 ["MORTI","Mortinatalité (pour 1 000 naissances)","pm"],["FPN","Faible poids de naissance (< 2 500 g)","pct"],["CPON","CPoN dans les 48 h","pct"],
 ["PFPP","PF post-partum (méthode adoptée)","pct"],["NN7","Mortalité néonatale précoce (pour 1 000 NV)","pm"]];

const fmtPct = v => (v*100).toLocaleString("fr-FR",{minimumFractionDigits:1,maximumFractionDigits:1}) + " %";
const fmt = (v,t) => v===null ? "" : t==="pct" ? fmtPct(v) : t==="rmm" ? Math.round(v).toLocaleString("fr-FR") : v.toLocaleString("fr-FR",{minimumFractionDigits:1,maximumFractionDigits:1}) + " ‰";
const fmtSeuil = (v,t) => t==="pct" ? Math.round(v*100) + " %" : v.toLocaleString("fr-FR");

function remplir(id, items){
  const s = document.getElementById(id);
  s.innerHTML = '<option value="-1">Tous</option>' + items.map((v,i)=>`<option value="${i}">${v}</option>`).join("");
  s.addEventListener("change", maj);
}
remplir("f-d", M.districts); remplir("f-y", M.annees); remplir("f-a", M.tranches);
document.getElementById("raz").addEventListener("click", ()=>{["f-d","f-y","f-a"].forEach(i=>document.getElementById(i).value="-1"); maj();});

function filtre(f, ignorer){
  const idx = [];
  for (let i=0;i<N;i++){
    if (f.d>=0 && ignorer!=="d" && D.d[i]!==f.d) continue;
    if (f.y>=0 && ignorer!=="y" && D.y[i]!==f.y) continue;
    if (f.a>=0 && D.a[i]!==f.a) continue;
    idx.push(i);
  }
  return idx;
}
const somme = (idx, k, val=1) => idx.reduce((s,i)=>s+(D[k][i]===val?1:0),0);
const ratio = (n,d,mult=1) => d>0 ? n/d*mult : null;

function indicateurs(idx){
  const n = idx.length, nv = somme(idx,"nv");
  const fpO = somme(idx.filter(i=>D.nv[i]===1),"fp",1), fpN = somme(idx.filter(i=>D.nv[i]===1),"fp",0);
  const cpO = somme(idx,"cp",1), cpN = somme(idx,"cp",0);
  const pfO = somme(idx,"pf",1), pfN = somme(idx,"pf",0);
  return {
    CPN1T1: ratio(somme(idx,"t1"),n), CPN4: ratio(somme(idx,"c4"),n), TPI3: ratio(somme(idx,"tp"),n),
    ACCFS: ratio(somme(idx,"l",0),n), CES: ratio(somme(idx,"ce"),n), RMM: ratio(somme(idx,"dm"),nv,100000),
    MORTI: ratio(somme(idx,"mn"),n,1000), FPN: ratio(fpO,fpO+fpN), CPON: ratio(cpO,cpO+cpN),
    PFPP: ratio(pfO,pfO+pfN), NN7: ratio(somme(idx,"nn",1),nv,1000), _n:n, _nv:nv,
    _cpn: n ? idx.reduce((s,i)=>s+D.nc[i],0)/n : null };
}
function statut(code, v){
  if (v===null) return "";
  const s = M.seuils[code];
  if (s.sens===">=") return v>=s.vert ? "Atteint" : v<s.rouge ? "Insuffisant" : "Intermédiaire";
  if (s.sens==="<=") return v<=s.vert ? "Atteint" : v>s.rouge ? "Insuffisant" : "Intermédiaire";
  return v<s.rouge ? "Insuffisant" : v<=s.vert ? "Atteint" : "Intermédiaire";
}
function cible(code,t){
  const s = M.seuils[code];
  if (s.sens===">=") return "Cible ≥ " + fmtSeuil(s.vert,t);
  if (s.sens==="<=") return "Cible ≤ " + fmtSeuil(s.vert,t) + (t==="rmm"?" /100 000":t==="pm"?" ‰":"");
  return "Plage cible " + fmtSeuil(s.rouge,t) + " à " + fmtSeuil(s.vert,t);
}

Chart.defaults.font.family = "Arial, Helvetica, sans-serif";
Chart.defaults.font.size = 11;
Chart.defaults.color = "#595959";
const pctAxe = {beginAtZero:true, ticks:{callback:v=>Math.round(v*100)+" %"}, grid:{color:"#E3E3E3"}};
const tipPct = {callbacks:{label:c=>`${c.dataset.label ? c.dataset.label+" : " : ""}${fmtPct(c.parsed.y ?? c.parsed.x)}`}};
const MOIS = ["janv.","févr.","mars","avr.","mai","juin","juil.","août","sept.","oct.","nov.","déc."];
const charts = {};
function graphe(id, cfg){ if (charts[id]) { charts[id].data = cfg.data; charts[id].update(); } else charts[id] = new Chart(document.getElementById(id), cfg); }

function maj(){
  const f = {d:+document.getElementById("f-d").value, y:+document.getElementById("f-y").value, a:+document.getElementById("f-a").value};
  const idx = filtre(f);
  const k = indicateurs(idx);
  document.getElementById("eff").textContent = `Effectif : ${k._n.toLocaleString("fr-FR")} femmes`;
  let h = "";
  for (const [code,lab,t] of CARTES){
    const v = k[code], st = statut(code,v);
    h += `<div class="carte ${st}"><h2>${lab}</h2><div class="zone"><div class="v">${v===null?"-":fmt(v,t)}</div><div class="s">${st}</div></div><div class="c">${cible(code,t)}</div></div>`;
  }
  h += `<div class="carte"><h2>Femmes suivies</h2><div class="zone"><div class="v">${k._n.toLocaleString("fr-FR")}</div><div class="s">Nb moyen de CPN : ${k._cpn===null?"-":k._cpn.toLocaleString("fr-FR",{maximumFractionDigits:1,minimumFractionDigits:1})}</div></div><div class="c">Naissances vivantes : ${k._nv.toLocaleString("fr-FR")}</div></div>`;
  document.getElementById("cartes").innerHTML = h;

  // Districts (filtres année et âge)
  const idxD = filtre(f,"d");
  const parD = M.districts.map((_,j)=>idxD.filter(i=>D.d[i]===j));
  const tauxFS = parD.map(x=>ratio(somme(x,"l",0),x.length) ?? 0);
  const best = tauxFS.indexOf(Math.max(...tauxFS)), worst = tauxFS.indexOf(Math.min(...tauxFS));
  document.getElementById("best").textContent = `Accouchements en formation sanitaire : meilleur district ${M.districts[best]}, plus faible ${M.districts[worst]}.`;
  graphe("g-dist",{type:"bar",data:{labels:M.districts,datasets:[
    {label:"CPN4+",data:parD.map(x=>ratio(somme(x,"c4"),x.length) ?? 0),backgroundColor:PALETTE[0]},
    {label:"Accouch. FS",data:tauxFS,backgroundColor:PALETTE[1]},
    {label:"CPoN 48 h",data:parD.map(x=>{const o=somme(x,"cp",1),n=somme(x,"cp",0);return ratio(o,o+n) ?? 0;}),backgroundColor:PALETTE[2]}]},
    options:{maintainAspectRatio:false,scales:{y:{...pctAxe,max:1}},plugins:{legend:{position:"bottom"},tooltip:tipPct}}});

  // Mois (filtres district et âge, années comparées)
  const idxM = filtre(f,"y");
  graphe("g-mois",{type:"line",data:{labels:MOIS,datasets:M.annees.map((an,j)=>({label:an,
    data:MOIS.map((_,m)=>{const x=idxM.filter(i=>D.y[i]===j&&D.m[i]===m+1);return ratio(somme(x,"t1"),x.length) ?? 0;}),
    borderColor:PALETTE[j],backgroundColor:PALETTE[j],borderDash:j?[6,4]:[],pointRadius:3,tension:0}))},
    options:{maintainAspectRatio:false,scales:{y:pctAxe},plugins:{legend:{position:"bottom"},tooltip:tipPct}}});

  // Complications
  graphe("g-comp",{type:"bar",data:{labels:M.complications,datasets:[{label:"",
    data:M.complications.map((_,j)=>ratio(somme(idx,"cx",j),idx.length) ?? 0),backgroundColor:PALETTE[0]}]},
    options:{indexAxis:"y",maintainAspectRatio:false,scales:{x:pctAxe,y:{grid:{display:false}}},plugins:{legend:{display:false},tooltip:tipPct}}});

  // Lieu selon nombre de CPN
  const groupes = [1,2,3,4,5,6];
  const lab = groupes.map(g=>g===6?"6+ CPN":g+" CPN");
  const parG = groupes.map(g=>idx.filter(i=>g===6?D.nc[i]>=6:D.nc[i]===g));
  const coul = [PALETTE[0],PALETTE[3],PALETTE[2]];
  graphe("g-lieu",{type:"bar",data:{labels:lab,datasets:M.lieux.map((li,j)=>({label:li,
    data:parG.map(x=>ratio(somme(x,"l",j),x.length) ?? 0),backgroundColor:coul[j]}))},
    options:{maintainAspectRatio:false,scales:{x:{stacked:true,grid:{display:false}},y:{...pctAxe,stacked:true,max:1}},plugins:{legend:{position:"bottom"},tooltip:tipPct}}});
}
window.indicateursPour = (d,y,a) => indicateurs(filtre({d,y,a}));
maj();
</script>
</body>
</html>
"""

out = RACINE / "docs" / "index.html"
out.parent.mkdir(exist_ok=True)
html = (HTML.replace("__DATA__", json.dumps(data, separators=(",", ":")))
            .replace("__META__", json.dumps(meta, ensure_ascii=False, separators=(",", ":"))))
out.write_text(html, encoding="utf-8")
print(f"Page écrite : {out} ({out.stat().st_size / 1024:.0f} Ko)")
