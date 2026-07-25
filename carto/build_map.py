# -*- coding: utf-8 -*-
import json, re, openpyxl

ws = openpyxl.load_workbook('/sessions/optimistic-exciting-cori/mnt/Court-Circuit/producteurs.xlsx')['Producteurs']
rows = []
for r in ws.iter_rows(min_row=2, values_only=True):
    nom,bio,ville,dept,prod,adr,site,mail,tel = r[:9]
    rows.append(dict(nom=nom,bio=bio or '',ville=ville,dept=dept,prod=prod or '',adr=adr or '',site=site or '',mail=mail or '',tel=tel or ''))

coords_raw = """0,48.48371,0.65407,0.95,s
1,48.35798,0.68494,0.52,s
2,48.65826,0.40343,0.66,s
3,48.35597,0.66946,0.67,s
4,48.39004,0.42909,0.94,s
5,48.37778,0.56124,0.7,s
6,48.32437,0.65603,0.94,s
7,48.49474,0.31773,0.56,m
8,48.82154,0.25764,0.93,s
9,48.43017,0.8727,0.94,s
10,48.42875,0.77272,0.82,s
11,48.3583,0.70692,0.6,l
12,48.34727,0.91968,0.95,h
13,48.45034,0.55893,0.67,s
14,48.18194,0.72864,0.67,s
15,48.37811,0.83148,0.64,s
16,48.47341,1.00863,0.96,h
17,48.67379,1.21509,0.93,l
18,48.53762,-0.24078,0.58,s
19,48.51566,-0.02153,0.69,s
20,48.77498,0.34999,0.6,m
21,48.82806,0.22389,0.57,s
22,48.36966,0.64609,0.6,s
23,48.39445,0.45806,0.74,s
24,48.41281,0.9411,0.94,s
25,48.29717,0.75408,0.66,s
26,48.45194,0.9802,0.79,s
27,48.52334,0.21061,0.69,h
28,48.57875,0.41996,0.67,s
29,48.62883,0.47603,0.94,h
30,48.35129,0.3787,0.96,h
31,48.48357,0.65661,0.95,h
32,48.6026,-0.04243,0.93,l
33,48.60781,0.17324,0.59,s
34,48.6011,0.17057,0.96,h
35,48.59651,-0.10783,0.71,s
36,48.60463,0.28734,0.66,s
37,48.49051,0.45625,0.66,s
38,48.51255,0.35403,0.95,h
39,48.51243,0.35416,0.95,h
40,48.57011,0.33636,0.64,s
41,48.57006,0.2653,0.49,m
42,48.4348,0.08364,0.97,h
43,48.48812,0.62929,0.93,s
44,48.42965,0.55886,0.69,s
45,48.61659,0.38293,0.93,s"""
C = {}
for line in coords_raw.strip().splitlines():
    p = line.split(',')
    C[int(p[0])] = (float(p[1]), float(p[2]), float(p[3]), p[4])

def color(bio):
    return {'oui':'#2e7d32','non':'#c62828','En partie':'#f57f17'}.get(bio,'#9e9e9e')

# (mots-clés, emoji, libellé)
RULES = [
    (['magasin','point de vente','intermédiaire'],'🛒','Magasin / point de vente'),
    (['légume','maraîch','maraich'],'🥕','Légumes'),
    (['fruit','pomme à','pommes à','petits fruits'],'🍎','Fruits'),
    (['fromage','laitier','laitage','yaourt','crème','camembert','tomme','faisselle','lait cru','riz au lait','beurre'],'🧀','Produits laitiers'),
    (['viande','bœuf','boeuf','veau','porc','agneau','cerf','boucherie','charcuterie','daguet','mouton'],'🥩','Viande / charcuterie'),
    (['volaille','poulet','canard','pintade','dinde','oie'],'🍗','Volaille'),
    (['ŒUF'],'🥚','Œufs'),  # traité par regex (voir EGG_RE)
    (['pain','boulang','galette','crêpe','crepe','brioche','cookies'],'🥖','Pain / boulangerie'),
    (['pâtes','tagliatelle','frisotis'],'🍝','Pâtes'),
    (['bière','biere'],'🍺','Bière'),
    (['cidre','poiré','pétillant','petillant','boisson','apéritif','aperitif','calvados','vinaigre','jus'],'🍏','Cidre / jus / boissons'),
    (['miel','pain d','épice'],'🍯','Miel'),
    (['tisane','plantes','aromat','herbor','sirop','baume','alcoolature'],'🌿','Tisanes / plantes'),
    (['huile'],'🫒','Huile'),
    (['farine','céréale','cereale','blé','froment'],'🌾','Farine / céréales'),
    (['confiture','gelée','gelees','caramel'],'🍓','Confitures'),
    (['chips','pomme de terre'],'🥔','Chips / pommes de terre'),
    (['conserve','pesto','caviar','soupe','sauce','plats cuisinés','plat cuisiné'],'🥫','Conserves / plats'),
    (['champignon'],'🍄','Champignons'),
    (['légumineuse','lentille','pois chiche'],'🫘','Légumineuses'),
    (['fleur'],'🌸','Fleurs comestibles'),
    (['épicerie','epicerie'],'🛒','Magasin / point de vente'),
]
EGG_RE = re.compile(r'(?<![a-zà-ÿ])(œufs?|oeufs?|pondeuse)')

def categorize(nom, prod):
    t = (nom + ' ' + prod).lower()
    matches = []  # list of (emoji,label)
    seen = set()
    for kws, e, lab in RULES:
        if lab in seen:
            continue
        matched = EGG_RE.search(t) if e == '🥚' else any(k in t for k in kws)
        if matched:
            matches.append((e, lab)); seen.add(lab)
    if not matches:
        matches = [('📍', 'Autre')]
    return matches

feats = []
for i, r in enumerate(rows):
    lat, lon, score, typ = C[i]
    matches = categorize(r['nom'], r['prod'])
    feats.append(dict(nom=r['nom'], bio=r['bio'], ville=r['ville'], dept=r['dept'],
                      prod=r['prod'], adr=r['adr'], site=r['site'], mail=r['mail'], tel=r['tel'],
                      lat=lat, lon=lon, approx=(score < 0.65 or typ in ('m','l')),
                      color=color(r['bio']),
                      emo=[e for e,l in matches][:4],
                      cats=[l for e,l in matches]))

DATA = json.dumps(feats, ensure_ascii=False)
# ordre d'affichage des catégories dans le filtre = ordre des RULES
CAT_ORDER = []
for _,e,lab in RULES:
    if lab not in CAT_ORDER:
        CAT_ORDER.append([e,lab])
CAT_ORDER.append(['📍','Autre'])
CATS = json.dumps(CAT_ORDER, ensure_ascii=False)

HTML = r"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<title>Carte des producteurs — Court-Circuit</title>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.css"/>
<script src="https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/leaflet.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
  html,body{margin:0;height:100%;font-family:Arial,Helvetica,sans-serif}
  #map{height:100%}
  .panel{position:absolute;top:10px;left:60px;z-index:1200;background:#fff;padding:8px 10px;border-radius:6px;
         box-shadow:0 1px 5px rgba(0,0,0,.35);font-size:13px;width:300px;max-height:92vh;overflow:auto}
  .panel .ttl{font-weight:bold;margin-bottom:4px}
  .panel .row{display:flex;gap:4px;align-items:center;margin:3px 0;flex-wrap:wrap}
  .panel input[type=text]{flex:1;min-width:110px}
  .panel input[type=number]{width:55px}
  .panel button{cursor:pointer}
  .panel details{margin:6px 0;border-top:1px solid #eee;padding-top:4px}
  .panel summary{cursor:pointer;font-weight:bold;font-size:12px}
  .catgrid{display:grid;grid-template-columns:1fr 1fr;gap:1px 8px;margin-top:4px}
  .catgrid label{font-size:12px;display:flex;align-items:center;gap:4px}
  .biorow label{font-size:12px;margin-right:8px;white-space:nowrap}
  .mini{font-size:11px;color:#666}
  .msg{color:#b26a00;font-size:11px;min-height:12px;margin-top:4px}
  .chips{display:flex;flex-wrap:wrap;gap:3px;margin:3px 0}
  .chip{background:#e3f2fd;border:1px solid #90caf9;border-radius:10px;padding:0 6px;font-size:11px;cursor:pointer}
  .chip:after{content:' \2715';color:#1565c0}
  .candlist{max-height:120px;overflow:auto;border:1px solid #eee;border-radius:4px;margin:2px 0}
  .candlist .it{padding:2px 5px;font-size:12px;cursor:pointer;border-bottom:1px solid #f3f3f3;display:flex;justify-content:space-between;gap:6px}
  .candlist .it:hover{background:#f1f8e9}
  .candlist .it.added{color:#9e9e9e;background:#fafafa}
  .stops{margin:2px 0;padding-left:20px}
  .stops li{font-size:12px;margin:1px 0}
  .stops .x{color:#c62828;cursor:pointer;font-weight:bold;margin-left:6px}
  .depmk{background:#1b5e20;color:#fff;border-radius:50%;width:22px;height:22px;line-height:22px;text-align:center;font-weight:bold;box-shadow:0 1px 3px #0006}
  .arrmk{background:#b71c1c;color:#fff;border-radius:50%;width:22px;height:22px;line-height:22px;text-align:center;font-weight:bold;box-shadow:0 1px 3px #0006}
  .stopmk{background:#6a1b9a;color:#fff;border-radius:50%;width:20px;height:20px;line-height:20px;text-align:center;font-weight:bold;font-size:12px;box-shadow:0 1px 3px #0006;cursor:pointer}
  .legend{background:#fff;padding:8px 10px;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.3);font-size:12px;line-height:1.5}
  .legend b{display:block;margin-bottom:3px}
  .ring{display:inline-block;width:12px;height:12px;border-radius:50%;margin-right:6px;vertical-align:middle;border:3px solid;background:#fff}
  .pin{display:inline-flex;gap:1px;align-items:center;background:#fff;border:3px solid;border-radius:14px;
       padding:1px 4px;box-shadow:0 1px 3px rgba(0,0,0,.4);font-size:16px;line-height:1;white-space:nowrap}
  .popup h3{margin:0 0 4px;font-size:15px}
  .popup .meta{color:#555;font-size:12px;margin-bottom:5px}
  .popup .prod{font-size:13px;margin-bottom:6px}
  .popup a{color:#1565c0}
  .approx{color:#b26a00;font-size:11px;font-style:italic;margin-top:4px}
  #cropbox{position:absolute;z-index:1100;border:2px dashed #1565c0;box-shadow:0 0 0 9999px rgba(0,0,0,.35);
           pointer-events:none;display:none}
  #cropbox .cl{position:absolute;top:2px;left:4px;background:#1565c0;color:#fff;font-size:11px;padding:1px 5px;border-radius:3px}
</style>
</head>
<body>
<div id="map"></div>
<div id="cropbox"><span class="cl">Zone imprimée</span></div>
<div class="panel">
  <div class="ttl">Producteurs &amp; partenaires — Court-Circuit</div>
  <div class="row">
    <label>Centrer&nbsp;:</label>
    <input type="text" id="loc" placeholder="commune, adresse…"/>
    <button id="goLoc">Aller</button>
  </div>
  <div class="row">
    <label>Rayon&nbsp;:</label>
    <input type="number" id="rad" min="0" step="1" placeholder="km"/><span>km</span>
    <button id="applyRad">Filtrer</button><button id="resetRad">Tout</button>
  </div>

  <details open>
    <summary>Filtre produits</summary>
    <div class="row"><button id="catAll">Tout</button><button id="catNone">Aucun</button></div>
    <div class="catgrid" id="catgrid"></div>
  </details>

  <details open>
    <summary>Filtre bio</summary>
    <div class="row biorow" id="biorow">
      <label><input type="checkbox" class="bf" value="oui" checked/> Oui</label>
      <label><input type="checkbox" class="bf" value="En partie" checked/> En partie</label>
      <label><input type="checkbox" class="bf" value="non" checked/> Non</label>
      <label><input type="checkbox" class="bf" value="inconnu" checked/> Inconnu</label>
    </div>
  </details>

  <details>
    <summary>Circuits (tournées)</summary>
    <div class="row"><label>Départ&nbsp;:</label><input type="text" id="cDep" placeholder="commune, adresse…"/><button id="cDepGo" title="Localiser">📍</button></div>
    <div class="row"><label>Arrivée&nbsp;:</label><input type="text" id="cArr" placeholder="(= départ par défaut)"/><button id="cArrReset" title="Réinitialiser au départ">↺</button></div>
    <div class="row mini">« Passer par » — filtres de sélection :</div>
    <div class="row"><input type="text" id="cName" placeholder="filtre par nom…"/></div>
    <div class="row biorow">
      <label><input type="checkbox" class="cbf" value="oui" checked/> Oui</label>
      <label><input type="checkbox" class="cbf" value="En partie" checked/> Partiel</label>
      <label><input type="checkbox" class="cbf" value="non" checked/> Non</label>
      <label><input type="checkbox" class="cbf" value="inconnu" checked/> Inconnu</label>
    </div>
    <div class="row"><label>Type&nbsp;:</label><select id="cType"><option value="">— ajouter un type —</option></select></div>
    <div id="cTypeChips" class="chips"></div>
    <div class="row"><label>Dist. max au départ&nbsp;:</label><input type="number" id="cDist" min="0" step="1" placeholder="km"/><span>km</span></div>
    <div class="mini">Lieux disponibles (clic pour ajouter) :</div>
    <div id="cCand" class="candlist"></div>
    <div class="mini">Arrêts du circuit (clic sur ✕ pour retirer) :</div>
    <ol id="cStops" class="stops"></ol>
    <div class="row">
      <label>Critère&nbsp;:</label>
      <select id="cCrit"><option value="shortest" selected>Le plus court</option><option value="fastest">Le plus rapide</option></select>
      <label><input type="checkbox" id="cAvoid"/> Éviter autoroutes</label>
    </div>
    <div class="row">
      <button id="cCompute">Calculer le circuit</button>
      <button id="cClear">Effacer</button>
    </div>
    <div class="mini" id="cInfo"></div>
    <div class="row">
      <button id="cSave">Enregistrer</button>
      <button id="cExport">Exporter JSON</button>
      <button id="cImport">Importer JSON</button>
      <input type="file" id="cFile" accept="application/json" style="display:none"/>
    </div>
    <div class="mini">Circuits enregistrés :</div>
    <div id="cSaved" class="candlist"></div>
  </details>

  <details>
    <summary>Export PDF</summary>
    <div class="row">
      <label>Format&nbsp;:</label>
      <select id="fmt"><option value="a4" selected>A4</option><option value="a3">A3</option><option value="a5">A5</option><option value="letter">Letter</option></select>
      <label>Sens&nbsp;:</label>
      <select id="orient"><option value="landscape" selected>Paysage</option><option value="portrait">Portrait</option></select>
    </div>
    <div class="row">
      <button id="preview">Aperçu zone</button>
      <button id="exportPdf">Exporter PDF</button>
    </div>
    <div class="mini">La zone en pointillés bleus sera imprimée. Les légendes sont toujours ajoutées.</div>
  </details>

  <details>
    <summary>Données producteurs</summary>
    <div class="row">
      <button id="dImport">Importer xlsx</button>
      <button id="dExport">Exporter xlsx</button>
      <input type="file" id="dFile" accept=".xlsx,.xls" style="display:none"/>
    </div>
    <div class="row"><button id="dReset">Revenir aux données d'origine</button></div>
    <div class="mini" id="dStatus"></div>
    <div class="mini">Colonnes lues : Nom du producteur, Bio ?, Ville, Département, Liste sommaire des produits, Adresse complète, Site web, Courriel de contact, Téléphone de contact. Optionnelles : Catégories (séparées par « ; »), Lat, Lng.</div>
  </details>

  <div class="msg" id="msg"></div>
</div>
<script>
var BAKED = __DATA__;
var RULES = __RULES__;
var CATS = __CATS__;
var DATA = (function(){ try{ var d=JSON.parse(localStorage.getItem('courtcircuit_data')||'null'); return (d&&d.length)?d:BAKED; }catch(e){ return BAKED; } })();
// ---- catégorisation / couleur (source unique = RULES émises depuis Python) ----
function ccNorm(s){return (s==null?'':(''+s)).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'').trim();}
var CC_EGG=/(?<![a-zà-ÿ])(œufs?|oeufs?|pondeuse)/;
var LAB2EMO={}; RULES.forEach(function(r){ if(!(r[2] in LAB2EMO)) LAB2EMO[r[2]]=r[1]; });
function ccColor(bio){return {'oui':'#2e7d32','non':'#c62828','En partie':'#f57f17'}[bio]||'#9e9e9e';}
function ccCategorize(nom,prod){
  var t=(''+(nom||'')+' '+(prod||'')).toLowerCase(), matches=[], seen={};
  RULES.forEach(function(r){ var kws=r[0],e=r[1],lab=r[2]; if(seen[lab])return;
    var m=(e==='🥚')?CC_EGG.test(t):kws.some(function(k){return t.indexOf(k)>=0;});
    if(m){matches.push([e,lab]);seen[lab]=1;} });
  if(!matches.length) matches=[['📍','Autre']];
  return {emo:matches.map(function(x){return x[0];}).slice(0,4), cats:matches.map(function(x){return x[1];})};
}
var BIOCOL = {'oui':'#2e7d32','En partie':'#f57f17','non':'#c62828','inconnu':'#9e9e9e'};

var ign = L.tileLayer('https://data.geopf.fr/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=GEOGRAPHICALGRIDSYSTEMS.PLANIGNV2&STYLE=normal&TILEMATRIXSET=PM&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&FORMAT=image/png',
  {maxZoom:18, crossOrigin:'anonymous', attribution:'&copy; <a href="https://www.ign.fr/">IGN-F/Géoportail</a>'});
var ortho = L.tileLayer('https://data.geopf.fr/wmts?SERVICE=WMTS&REQUEST=GetTile&VERSION=1.0.0&LAYER=ORTHOIMAGERY.ORTHOPHOTOS&STYLE=normal&TILEMATRIXSET=PM&TILEMATRIX={z}&TILEROW={y}&TILECOL={x}&FORMAT=image/jpeg',
  {maxZoom:19, crossOrigin:'anonymous', attribution:'&copy; <a href="https://www.ign.fr/">IGN-F/Géoportail</a>'});
var map = L.map('map', {layers:[ign], preferCanvas:false});
L.control.layers({'Plan IGN':ign,'Vue aérienne (IGN)':ortho}).addTo(map);

function esc(s){return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');}
function bioKey(f){return f.bio ? f.bio : 'inconnu';}

var markers = [];
DATA.forEach(function(f){
  var w=f.emo.length*20+12,h=26;
  var icon=L.divIcon({className:'',iconSize:[w,h],iconAnchor:[w/2,h/2],
    html:'<div class="pin" style="border-color:'+f.color+'">'+f.emo.map(function(e){return '<span>'+e+'</span>';}).join('')+'</div>'});
  var m=L.marker([f.lat,f.lon],{icon:icon});
  var p='<div class="popup"><h3>'+esc(f.nom)+'</h3><div class="meta">'+esc(f.ville)+' ('+esc(f.dept)+')'+(f.bio?(' &middot; bio : '+esc(f.bio)):'')+'</div>';
  if(f.prod) p+='<div class="prod">'+esc(f.prod)+'</div>';
  var L2=[];
  if(f.adr)L2.push(esc(f.adr));
  if(f.tel)L2.push('Tél : '+esc(f.tel));
  if(f.mail)L2.push('<a href="mailto:'+esc(f.mail)+'">'+esc(f.mail)+'</a>');
  if(f.site)L2.push('<a href="'+esc(f.site)+'" target="_blank" rel="noopener">site web</a>');
  p+='<div style="font-size:12px">'+L2.join('<br>')+'</div>';
  if(f.approx)p+='<div class="approx">Localisation approximative (centrée sur la commune).</div>';
  p+='</div>';
  m.bindPopup(p); m.bindTooltip(f.nom,{direction:'top'});
  markers.push({m:m, ll:L.latLng(f.lat,f.lon), feat:f});
});
var group=L.featureGroup(markers.map(function(o){return o.m;})).addTo(map);
map.fitBounds(group.getBounds().pad(0.08));

// ----- filtre produits : cases à cocher -----
var grid=document.getElementById('catgrid');
CATS.forEach(function(c){
  var id='c_'+c[1].replace(/[^a-z]/gi,'');
  var lab=document.createElement('label');
  lab.innerHTML='<input type="checkbox" class="cf" value="'+c[1]+'" checked/> '+c[0]+' '+c[1];
  grid.appendChild(lab);
});
function selCats(){var s=new Set();document.querySelectorAll('.cf:checked').forEach(function(x){s.add(x.value);});return s;}
function selBios(){var s=new Set();document.querySelectorAll('.bf:checked').forEach(function(x){s.add(x.value);});return s;}

var circle=null, centerMk=null;
function radiusKm(){var v=parseFloat(document.getElementById('rad').value);return v>0?v:0;}
function radiusActive(){return window._center && radiusKm()>0;}

function passes(o){
  var f=o.feat;
  if(!selBios().has(bioKey(f))) return false;
  var sc=selCats();
  if(sc.size===0) return false;
  if(!f.cats.some(function(c){return sc.has(c);})) return false;
  if(radiusActive() && window._center.distanceTo(o.ll) > radiusKm()*1000) return false;
  return true;
}
function applyFilters(fit){
  var shown=0, b=[];
  markers.forEach(function(o){
    if(passes(o)){ if(!map.hasLayer(o.m)) o.m.addTo(map); shown++; b.push(o.ll); }
    else if(map.hasLayer(o.m)) map.removeLayer(o.m);
  });
  if(circle){map.removeLayer(circle);circle=null;}
  if(radiusActive()){
    circle=L.circle(window._center,{radius:radiusKm()*1000,color:'#1565c0',weight:2,fillColor:'#42a5f5',fillOpacity:0.12}).addTo(map);
  }
  var msg=document.getElementById('msg'); msg.style.color='#333';
  msg.textContent=shown+' lieu(x) affiché(s)'+(radiusActive()?(' dans '+radiusKm()+' km'):'')+'.';
  if(fit && b.length) map.fitBounds(L.latLngBounds(b).pad(0.12));
}
document.querySelectorAll('.cf,.bf').forEach(function(x){x.addEventListener('change',function(){applyFilters(false);});});
document.getElementById('catAll').onclick=function(){document.querySelectorAll('.cf').forEach(function(x){x.checked=true;});applyFilters(false);};
document.getElementById('catNone').onclick=function(){document.querySelectorAll('.cf').forEach(function(x){x.checked=false;});applyFilters(false);};

// ----- centrer / rayon -----
function setCenter(ll,label){
  if(centerMk)map.removeLayer(centerMk);
  centerMk=L.circleMarker(ll,{radius:6,color:'#1565c0',weight:2,fillColor:'#42a5f5',fillOpacity:1}).addTo(map);
  window._center=ll; window._centerLabel=label||'';
}
document.getElementById('applyRad').onclick=function(){
  if(radiusKm()<=0){document.getElementById('msg').style.color='#b26a00';document.getElementById('msg').textContent='Indique un rayon en km.';return;}
  if(!window._center){ setCenter(map.getCenter(),'centre de la carte'); }
  applyFilters(true);
};
document.getElementById('resetRad').onclick=function(){document.getElementById('rad').value='';applyFilters(true);};
function goLoc(){
  var q=document.getElementById('loc').value.trim(), msg=document.getElementById('msg');
  if(!q){msg.textContent='Saisis une commune ou une adresse.';return;}
  msg.style.color='#333';msg.textContent='Recherche…';
  fetch('https://api-adresse.data.gouv.fr/search/?limit=1&q='+encodeURIComponent(q))
   .then(function(r){return r.json();})
   .then(function(j){
     var f=j.features&&j.features[0];
     if(!f){msg.style.color='#b26a00';msg.textContent='Localité introuvable.';return;}
     var ll=L.latLng(f.geometry.coordinates[1],f.geometry.coordinates[0]);
     setCenter(ll,f.properties.label); map.setView(ll,12);
     msg.style.color='#333';msg.textContent='Centré sur : '+f.properties.label;
     if(radiusKm()>0) applyFilters(true);
   }).catch(function(){msg.style.color='#b26a00';msg.textContent='Erreur de géocodage.';});
}
document.getElementById('goLoc').onclick=goLoc;
document.getElementById('loc').addEventListener('keydown',function(e){if(e.key==='Enter')goLoc();});

// ----- légende -----
var legend=L.control({position:'bottomright'});
legend.onAdd=function(){
  var d=L.DomUtil.create('div','legend');
  d.innerHTML='<b>Bordure = certification bio</b>'+
   '<span class="ring" style="border-color:#2e7d32"></span>Oui<br>'+
   '<span class="ring" style="border-color:#f57f17"></span>En partie<br>'+
   '<span class="ring" style="border-color:#c62828"></span>Non<br>'+
   '<span class="ring" style="border-color:#9e9e9e"></span>Non renseigné<br>'+
   '<b style="margin-top:6px">Icônes = types de produits</b>';
  return d;
};
legend.addTo(map);

// ----- export PDF -----
var FMT={a4:[210,297],a3:[297,420],a5:[148,210],letter:[215.9,279.4]};
var MARGIN=8, TITLEH=9;
function pageDimsMM(){
  var f=FMT[document.getElementById('fmt').value].slice();
  if(document.getElementById('orient').value==='landscape') f=[f[1],f[0]];
  return f; // [w,h] mm
}
function contentAspect(){
  var d=pageDimsMM();
  var cw=d[0]-2*MARGIN, ch=d[1]-2*MARGIN-TITLEH;
  return cw/ch;
}
function cropRectPx(){
  var el=document.getElementById('map');
  var W=el.clientWidth, H=el.clientHeight, R=contentAspect();
  var cw,ch;
  if(W/H > R){ ch=H; cw=H*R; } else { cw=W; ch=W/R; }
  return {x:(W-cw)/2, y:(H-ch)/2, w:cw, h:ch, W:W, H:H};
}
function updateCropBox(){
  var box=document.getElementById('cropbox');
  if(box.style.display==='none') return;
  var r=cropRectPx(), el=document.getElementById('map'), rect=el.getBoundingClientRect();
  box.style.left=(rect.left+r.x)+'px'; box.style.top=(rect.top+r.y)+'px';
  box.style.width=r.w+'px'; box.style.height=r.h+'px';
}
document.getElementById('preview').onclick=function(){
  var box=document.getElementById('cropbox');
  box.style.display = (box.style.display==='none'||!box.style.display)?'block':'none';
  updateCropBox();
};
document.getElementById('fmt').onchange=updateCropBox;
document.getElementById('orient').onchange=updateCropBox;
window.addEventListener('resize',updateCropBox);
map.on('move zoom resize',updateCropBox);

function drawLegendPDF(doc, x, y){
  // encadré légende (mm)
  var lines=[['Oui','#2e7d32'],['En partie','#f57f17'],['Non','#c62828'],['Non renseigné','#9e9e9e']];
  var w=42, h=6+lines.length*5+6;
  doc.setFillColor(255,255,255); doc.setDrawColor(120); doc.setLineWidth(0.2);
  doc.roundedRect(x, y, w, h, 1.5, 1.5, 'FD');
  doc.setFontSize(8); doc.setTextColor(20); doc.setFont(undefined,'bold');
  doc.text('Bordure = bio', x+3, y+5); doc.setFont(undefined,'normal');
  var yy=y+9;
  lines.forEach(function(l){
    var c=l[1]; var rC=parseInt(c.substr(1,2),16),gC=parseInt(c.substr(3,2),16),bC=parseInt(c.substr(5,2),16);
    doc.setDrawColor(rC,gC,bC); doc.setLineWidth(0.9); doc.circle(x+4, yy-1, 1.4, 'S');
    doc.setTextColor(30); doc.setFontSize(8); doc.text(l[0], x+7, yy);
    yy+=5;
  });
  doc.setFontSize(7); doc.setTextColor(90);
  doc.text('Icônes = types de produits', x+3, yy+0.5);
}
function emojiDataURL(e){
  var px=64, cv=document.createElement('canvas'); cv.width=cv.height=px; var c=cv.getContext('2d');
  c.font='48px "Segoe UI Emoji","Apple Color Emoji","Noto Color Emoji","Segoe UI Symbol",sans-serif';
  c.textAlign='center'; c.textBaseline='middle'; c.fillText(e, px/2, px/2+2);
  return cv.toDataURL('image/png');
}
// légende des types de produits, placée AU-DESSUS de la légende bio (même largeur)
function drawProductLegendPDF(doc, x, bottomY, cats, w){
  if(!cats.length) return bottomY;
  var rowH=3.6, head=5, pad=2, h=head+cats.length*rowH+pad, y=bottomY-h;
  doc.setFillColor(255,255,255); doc.setDrawColor(120); doc.setLineWidth(0.2);
  doc.roundedRect(x, y, w, h, 1.5, 1.5, 'FD');
  doc.setFontSize(8); doc.setTextColor(20); doc.setFont(undefined,'bold'); doc.text('Produits', x+3, y+4); doc.setFont(undefined,'normal');
  var yy=y+head+2;
  cats.forEach(function(c){
    try{ doc.addImage(emojiDataURL(c[0]),'PNG', x+2.4, yy-2.7, 3.2, 3.2); }catch(e){}
    var lab=c[1]; if(lab.length>24) lab=lab.slice(0,23)+'…';
    doc.setFontSize(6); doc.setTextColor(30); doc.text(lab, x+7, yy);
    yy+=rowH;
  });
  return y;
}
// légende des circuits affichés (nom + couleur), placée au-dessus de la légende produits
function drawCircuitLegendPDF(doc, x, bottomY, items, w){
  if(!items.length) return bottomY;
  var rowH=3.8, head=5, pad=2, h=head+items.length*rowH+pad, y=bottomY-h;
  doc.setFillColor(255,255,255); doc.setDrawColor(120); doc.setLineWidth(0.2);
  doc.roundedRect(x, y, w, h, 1.5, 1.5, 'FD');
  doc.setFontSize(8); doc.setTextColor(20); doc.setFont(undefined,'bold'); doc.text('Circuits affichés', x+3, y+4); doc.setFont(undefined,'normal');
  var yy=y+head+2;
  items.forEach(function(it){
    var c=it.color||'#000', rC=parseInt(c.substr(1,2),16),gC=parseInt(c.substr(3,2),16),bC=parseInt(c.substr(5,2),16);
    doc.setFillColor(rC,gC,bC); doc.rect(x+2.6, yy-2.4, 3, 3, 'F');
    var nm=it.name||''; if(nm.length>20) nm=nm.slice(0,19)+'…';
    var lab=nm+(it.distance?(' — '+(it.distance/1000).toFixed(0)+' km'):'');
    doc.setFontSize(6.2); doc.setTextColor(30); doc.text(lab, x+7, yy);
    yy+=rowH;
  });
  return y;
}

function roundRectPath(ctx,x,y,w,h,r){
  ctx.beginPath(); ctx.moveTo(x+r,y);
  ctx.arcTo(x+w,y,x+w,y+h,r); ctx.arcTo(x+w,y+h,x,y+h,r);
  ctx.arcTo(x,y+h,x,y,r); ctx.arcTo(x,y,x+w,y,r); ctx.closePath();
}
// Dessine, dans le repère de pixels écran (× s), le disque de rayon, les repères
// (cadre + emoji) et le point central, par-dessus les tuiles déjà composées.
function drawOverlaysOnCanvas(ctx, s){
  // disque de rayon — même repère que les repères ; rayon via projection exacte de Leaflet
  if(radiusActive()){
    var cpt=map.latLngToContainerPoint(window._center);
    var east=map.containerPointToLatLng(L.point(cpt.x+100, cpt.y));
    var mPer100=map.distance(window._center, east);
    var rpx=(radiusKm()*1000)*100/mPer100*s;
    ctx.beginPath(); ctx.arc(cpt.x*s, cpt.y*s, rpx, 0, 2*Math.PI);
    ctx.fillStyle='rgba(66,165,245,0.12)'; ctx.fill();
    ctx.lineWidth=2*s; ctx.strokeStyle='#1565c0'; ctx.stroke();
  }
  // repères (cadre coloré + emoji)
  var fs=16*s, pad=4*s, gap=2*s;
  ctx.font=fs+'px "Segoe UI Emoji","Apple Color Emoji","Noto Color Emoji","Segoe UI Symbol",sans-serif';
  ctx.textBaseline='middle';
  markers.forEach(function(o){
    if(!map.hasLayer(o.m)) return;
    var pt=map.latLngToContainerPoint(o.ll), x=pt.x*s, y=pt.y*s, emos=o.feat.emo;
    ctx.textAlign='left';
    var ws=emos.map(function(e){return ctx.measureText(e).width;});
    var totalW=ws.reduce(function(a,b){return a+b;},0)+gap*(emos.length-1)+pad*2;
    var h=fs+pad*1.2, bx=x-totalW/2, by=y-h/2;
    roundRectPath(ctx,bx,by,totalW,h,5*s);
    ctx.fillStyle='#fff'; ctx.fill();
    ctx.lineWidth=3*s; ctx.strokeStyle=o.feat.color; ctx.stroke();
    ctx.fillStyle='#000'; var cx2=bx+pad;
    emos.forEach(function(e,i){ ctx.fillText(e,cx2,y); cx2+=ws[i]+gap; });
  });
  // point central du filtre
  if(window._center){
    var c=map.latLngToContainerPoint(window._center);
    ctx.beginPath(); ctx.arc(c.x*s, c.y*s, 6*s, 0, 2*Math.PI);
    ctx.fillStyle='#42a5f5'; ctx.fill(); ctx.lineWidth=2*s; ctx.strokeStyle='#1565c0'; ctx.stroke();
  }
}
// Compose l'image (tuiles + overlays) dans un unique repère de pixels écran.
function composeMapCanvas(s){
  var mapEl=document.getElementById('map');
  var W=mapEl.clientWidth, H=mapEl.clientHeight;
  var cv=document.createElement('canvas'); cv.width=Math.round(W*s); cv.height=Math.round(H*s);
  var ctx=cv.getContext('2d');
  ctx.fillStyle='#ffffff'; ctx.fillRect(0,0,cv.width,cv.height);
  ctx.imageSmoothingEnabled=true;
  var mr=mapEl.getBoundingClientRect();
  // tuiles réellement affichées (couche de base active), positionnées via leur rect écran
  var tiles=mapEl.querySelectorAll('.leaflet-tile-pane img.leaflet-tile');
  var tainted=false;
  tiles.forEach(function(img){
    if(!img.complete || img.naturalWidth===0) return;
    if(img.style.opacity!=='' && parseFloat(img.style.opacity)===0) return;
    var rc=img.getBoundingClientRect();
    var x=(rc.left-mr.left)*s, y=(rc.top-mr.top)*s, w=rc.width*s, h=rc.height*s;
    try{ ctx.drawImage(img, x, y, w, h); }catch(e){ tainted=true; }
  });
  drawOverlaysOnCanvas(ctx, s);
  if(window.__drawCircuits) window.__drawCircuits(ctx, s);
  return {cv:cv, tainted:tainted};
}
document.getElementById('exportPdf').onclick=function(){
  var msg=document.getElementById('msg'); msg.style.color='#333'; msg.textContent='Génération du PDF…';
  try{
    var s=2, r=cropRectPx();
    var res=composeMapCanvas(s), canvas=res.cv;
    var cx=r.x*s, cy=r.y*s, cw=Math.round(r.w*s), ch=Math.round(r.h*s);
    var crop=document.createElement('canvas'); crop.width=cw; crop.height=ch;
    crop.getContext('2d').drawImage(canvas, cx, cy, cw, ch, 0, 0, cw, ch);
    var img=crop.toDataURL('image/jpeg',0.92);
    var jsPDF=window.jspdf.jsPDF;
    var doc=new jsPDF({orientation:document.getElementById('orient').value, unit:'mm', format:document.getElementById('fmt').value});
    var pw=doc.internal.pageSize.getWidth(), ph=doc.internal.pageSize.getHeight();
    doc.setFontSize(12); doc.setTextColor(20);
    doc.text('Producteurs & partenaires — Court-Circuit', MARGIN, MARGIN+4);
    var iw=pw-2*MARGIN, ih=ph-2*MARGIN-TITLEH;
    doc.addImage(img,'JPEG',MARGIN,MARGIN+TITLEH,iw,ih);
    doc.setDrawColor(150); doc.setLineWidth(0.2); doc.rect(MARGIN,MARGIN+TITLEH,iw,ih);
    var lx=MARGIN+iw-44, lw=42, bioY=MARGIN+TITLEH+ih-40;
    drawLegendPDF(doc, lx, bioY);
    var present={}; markers.forEach(function(o){ if(map.hasLayer(o.m)) o.feat.cats.forEach(function(c){present[c]=1;}); });
    var pcats=CATS.filter(function(c){return present[c[1]];});
    var prodTop=drawProductLegendPDF(doc, lx, bioY-2, pcats, lw);
    var circuits=(window.__circuitList?window.__circuitList():[]);
    drawCircuitLegendPDF(doc, lx, prodTop-2, circuits, lw);
    doc.setFontSize(7); doc.setTextColor(110);
    doc.text('© IGN-F/Géoportail — fond Plan IGN', MARGIN, ph-3);
    doc.save('carte_court-circuit.pdf');
    msg.textContent='PDF exporté.';
  }catch(e){
    msg.style.color='#b26a00'; msg.textContent='Échec export : '+e+' (si les tuiles bloquent le canevas, recharge la page puis réessaie).';
  }
};

/* ===== Données producteurs : import/export xlsx + persistance localStorage ===== */
(function(){
  var $=function(id){return document.getElementById(id);};
  var GC='courtcircuit_geocache', DK='courtcircuit_data';
  function status(t){ if($('dStatus')) $('dStatus').textContent=t||''; }
  var custom=false; try{ custom=!!JSON.parse(localStorage.getItem(DK)||'null'); }catch(e){}
  status(custom ? ('Données personnalisées ('+DATA.length+' lignes).') : ('Données d\'origine ('+DATA.length+' lignes).'));

  var COLS=[['nom',['nom du producteur','nom','producteur']],['bio',['bio ?','bio']],['ville',['ville']],
    ['dept',['departement','dept']],['prod',['liste sommaire des produits','produits','produit']],
    ['adr',['adresse complete','adresse']],['site',['site web','site']],
    ['mail',['courriel de contact','courriel','email','mail','e-mail']],['tel',['telephone de contact','telephone','tel']],
    ['catsOverride',['categories','categorie']],['lat',['lat','latitude']],['lng',['lng','lon','long','longitude']]];
  function resolver(headers){
    var map={}, nh=headers.map(function(h){return {h:h,n:ccNorm(h)};});
    COLS.forEach(function(c){ for(var i=0;i<nh.length;i++){ if(c[1].indexOf(nh[i].n)>=0){ map[c[0]]=nh[i].h; break; } } });
    return map;
  }
  function normBio(v){ var n=ccNorm(v); if(n.indexOf('oui')===0)return 'oui'; if(n.indexOf('non')===0)return 'non'; if(n.indexOf('partie')>=0)return 'En partie'; return ''; }
  function geocode(q){
    return fetch('https://api-adresse.data.gouv.fr/search/?limit=1&q='+encodeURIComponent(q))
      .then(function(r){return r.json();})
      .then(function(j){var f=j.features&&j.features[0];return f?{lat:+f.geometry.coordinates[1],lon:+f.geometry.coordinates[0],score:f.properties.score,type:f.properties.type}:null;})
      .catch(function(){return null;});
  }
  function pLimit(tasks,limit){return new Promise(function(resolve){var idx=0,done=0,res=[];if(!tasks.length){resolve(res);return;}function launch(){if(idx>=tasks.length)return;var cur=idx++;tasks[cur]().then(function(v){res[cur]=v;}).catch(function(){res[cur]=null;}).then(function(){done++;if(done===tasks.length)resolve(res);else launch();});}for(var i=0;i<Math.min(limit,tasks.length);i++)launch();});}

  function doImport(file){
    var rd=new FileReader();
    rd.onload=function(){
      try{
        var wb=XLSX.read(new Uint8Array(rd.result),{type:'array'});
        var ws=wb.Sheets[wb.SheetNames[0]];
        var rows=XLSX.utils.sheet_to_json(ws,{defval:''});
        if(!rows.length){status('Feuille vide.');return;}
        var R=resolver(Object.keys(rows[0]));
        if(!R.nom){status('Colonne « Nom du producteur » introuvable.');return;}
        var cache={}; try{cache=JSON.parse(localStorage.getItem(GC)||'{}');}catch(e){}
        var feats=[], geoTasks=[];
        rows.forEach(function(row){
          function g(f){ return R[f]!=null ? row[R[f]] : ''; }
          var nom=(''+g('nom')).trim(); if(!nom) return;
          var bio=normBio(g('bio')), prod=(''+g('prod')).trim(), ov=(''+g('catsOverride')).trim(), cat;
          if(ov){ var labs=ov.split(/[;,]/).map(function(x){return x.trim();}).filter(Boolean);
                  cat={cats:labs, emo:labs.map(function(l){return LAB2EMO[l]||'📍';}).filter(function(v,i,a){return a.indexOf(v)===i;}).slice(0,4)}; }
          else cat=ccCategorize(nom,prod);
          var f={nom:nom,bio:bio,ville:(''+g('ville')).trim(),dept:(''+g('dept')).trim(),prod:prod,
                 adr:(''+g('adr')).trim(),site:(''+g('site')).trim(),mail:(''+g('mail')).trim(),tel:(''+g('tel')).trim(),
                 emo:cat.emo,cats:cat.cats,color:ccColor(bio),lat:null,lon:null,approx:false};
          var lat=parseFloat((''+g('lat')).replace(',','.')), lng=parseFloat((''+g('lng')).replace(',','.'));
          if(isFinite(lat)&&isFinite(lng)){ f.lat=lat; f.lon=lng; }
          else if(cache[f.adr]){ f.lat=cache[f.adr].lat; f.lon=cache[f.adr].lon; f.approx=cache[f.adr].approx; }
          else if(f.adr){ geoTasks.push(function(){ return geocode(f.adr).then(function(r){ if(r){ f.lat=r.lat; f.lon=r.lon; f.approx=(r.score<0.65)||(r.type&&'ml'.indexOf(r.type[0])>=0); cache[f.adr]={lat:r.lat,lon:r.lon,approx:f.approx}; } }); }); }
          feats.push(f);
        });
        var done=0; if(geoTasks.length) status('Géocodage… 0/'+geoTasks.length);
        var tasks=geoTasks.map(function(t){return function(){return t().then(function(){done++;status('Géocodage… '+done+'/'+geoTasks.length);});};});
        pLimit(tasks,6).then(function(){
          var kept=feats.filter(function(f){return isFinite(f.lat)&&isFinite(f.lon);});
          var dropped=feats.length-kept.length;
          localStorage.setItem(GC,JSON.stringify(cache));
          localStorage.setItem(DK,JSON.stringify(kept));
          status('Importé : '+kept.length+' producteur(s)'+(dropped?(' · '+dropped+' sans coordonnées ignoré(s)'):'')+'. Rechargement…');
          setTimeout(function(){location.reload();},700);
        });
      }catch(e){ status('Erreur de lecture xlsx : '+e); }
    };
    rd.readAsArrayBuffer(file);
  }
  function doExport(){
    var rows=DATA.map(function(f){return {
      'Nom du producteur':f.nom,'Bio ?':f.bio,'Ville':f.ville,'Département':f.dept,
      'Liste sommaire des produits':f.prod,'Adresse complète':f.adr,'Site web':f.site,
      'Courriel de contact':f.mail,'Téléphone de contact':f.tel,
      'Catégories':(f.cats||[]).join('; '),'Lat':f.lat,'Lng':f.lon};});
    var ws=XLSX.utils.json_to_sheet(rows);
    var wb=XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb,ws,'Producteurs');
    XLSX.writeFile(wb,'producteurs.xlsx');
  }
  $('dImport').onclick=function(){$('dFile').click();};
  $('dFile').addEventListener('change',function(){ if(this.files&&this.files[0]) doImport(this.files[0]); this.value=''; });
  $('dExport').onclick=doExport;
  $('dReset').onclick=function(){ if(confirm('Revenir aux données d\'origine ? Les données importées seront oubliées.')){ localStorage.removeItem(DK); location.reload(); } };
})();

/* ===== Circuits — étape 2 : constructeur + calcul routier réel (IGN) + persistance ===== */
(function(){
  var ITI='https://data.geopf.fr/navigation/itineraire';
  var LS='courtcircuit_circuits';
  var MAXSTOPS=10;
  var circLayer=L.layerGroup().addTo(map);
  var depLL=null, arrLL=null, depMk=null, arrMk=null;
  var provLine=null, activeLayer=null, activeRoute=null, shownSaved={};
  var PALETTE=['#e6194B','#3cb44b','#4363d8','#f58231','#911eb4','#008080','#9A6324','#800000','#808000','#000075','#f032e6','#469990'];
  var ACTIVE='#6a1b9a';
  var NAME_MAX=22;   // troncature du nom d'exploitation sur l'export
  var stops=[];      // indices dans DATA (ordre courant)
  var selTypes=[];   // types de produits sélectionnés
  var lastResult=null;
  var $=function(id){return document.getElementById(id);};
  function info(t){$('cInfo').textContent=t||'';}
  function crit(){return $('cCrit').value;}
  function avoid(){return $('cAvoid').checked;}

  CATS.forEach(function(c){var o=document.createElement('option');o.value=c[1];o.textContent=c[0]+' '+c[1];$('cType').appendChild(o);});

  function geocode(q){
    return fetch('https://api-adresse.data.gouv.fr/search/?limit=1&q='+encodeURIComponent(q))
      .then(function(r){return r.json();})
      .then(function(j){var f=j.features&&j.features[0];return f?{ll:L.latLng(f.geometry.coordinates[1],f.geometry.coordinates[0]),label:f.properties.label}:null;});
  }
  function mkIcon(cls,txt){return L.divIcon({className:'',iconSize:[22,22],iconAnchor:[11,11],html:'<div class="'+cls+'">'+txt+'</div>'});}

  function setDep(){
    var q=$('cDep').value.trim(); if(!q){info('Saisis un lieu de départ.');return;}
    info('Recherche du départ…');
    geocode(q).then(function(g){
      if(!g){info('Départ introuvable.');return;}
      depLL=g.ll;
      if(depMk) circLayer.removeLayer(depMk);
      depMk=L.marker(depLL,{icon:mkIcon('depmk','D'),zIndexOffset:1000}).bindTooltip('Départ : '+g.label).addTo(circLayer);
      if(!$('cArr').value.trim()){$('cArr').value=$('cDep').value; setArr(true);}
      info('Départ : '+g.label); renderCand(); drawProv();
    });
  }
  function setArr(silent){
    var q=$('cArr').value.trim();
    if(!q){arrLL=null; if(arrMk){circLayer.removeLayer(arrMk);arrMk=null;} drawProv(); return;}
    geocode(q).then(function(g){
      if(!g){if(!silent)info('Arrivée introuvable.');return;}
      arrLL=g.ll;
      if(arrMk) circLayer.removeLayer(arrMk);
      arrMk=L.marker(arrLL,{icon:mkIcon('arrmk','A'),zIndexOffset:1000}).bindTooltip('Arrivée : '+g.label).addTo(circLayer);
      drawProv();
    });
  }

  function bioSelC(){var s=new Set();document.querySelectorAll('.cbf:checked').forEach(function(x){s.add(x.value);});return s;}
  function candidatePasses(f,i){
    var name=$('cName').value.trim().toLowerCase();
    if(name && f.nom.toLowerCase().indexOf(name)<0) return false;
    if(!bioSelC().has(f.bio?f.bio:'inconnu')) return false;
    if(selTypes.length && !selTypes.some(function(t){return f.cats.indexOf(t)>=0;})) return false;
    var dm=parseFloat($('cDist').value);
    if(dm>0 && depLL && depLL.distanceTo(markers[i].ll)>dm*1000) return false;
    return true;
  }
  function renderTypeChips(){
    var box=$('cTypeChips'); box.innerHTML='';
    selTypes.forEach(function(t){
      var c=document.createElement('span'); c.className='chip'; c.textContent=t;
      c.onclick=function(){selTypes=selTypes.filter(function(x){return x!==t;});renderTypeChips();renderCand();};
      box.appendChild(c);
    });
  }
  function renderCand(){
    var box=$('cCand'); box.innerHTML='';
    DATA.forEach(function(f,i){
      if(!candidatePasses(f,i)) return;
      var added=stops.indexOf(i)>=0;
      var d=document.createElement('div'); d.className='it'+(added?' added':'');
      var dtxt=depLL?(' · '+(depLL.distanceTo(markers[i].ll)/1000).toFixed(0)+' km'):'';
      d.innerHTML='<span>'+f.emo.join('')+' '+esc(f.nom)+(added?' ✓':'')+'</span><span class="mini">'+esc(f.ville)+dtxt+'</span>';
      d.onclick=function(){ if(added){stops=stops.filter(function(x){return x!==i;});} else {if(stops.length>=MAXSTOPS){info('Maximum '+MAXSTOPS+' arrêts.');return;} stops.push(i);} renderStops(); renderCand(); drawProv(); };
      box.appendChild(d);
    });
    if(!box.children.length) box.innerHTML='<div class="mini" style="padding:4px">Aucun lieu ne correspond.</div>';
  }
  function renderStops(){
    var ol=$('cStops'); ol.innerHTML='';
    stops.forEach(function(i){
      var f=DATA[i]; var li=document.createElement('li');
      li.innerHTML=esc(f.nom)+' <span class="mini">('+esc(f.ville)+')</span><span class="x" title="Retirer">✕</span>';
      li.querySelector('.x').onclick=function(){stops=stops.filter(function(x){return x!==i;});renderStops();renderCand();drawProv();};
      ol.appendChild(li);
    });
  }

  function clearRoute(){   // efface aperçu + circuit actif (pas les circuits enregistrés affichés)
    if(provLine){circLayer.removeLayer(provLine);provLine=null;}
    if(activeLayer){circLayer.removeLayer(activeLayer);activeLayer=null;}
    activeRoute=null;
  }
  function nnOrder(){   // ordre à vol d'oiseau (aperçu)
    if(!depLL) return stops.slice();
    var rem=stops.slice(), ord=[], cur=depLL;
    while(rem.length){var bi=0,bd=Infinity;rem.forEach(function(i,k){var d=cur.distanceTo(markers[i].ll);if(d<bd){bd=d;bi=k;}});ord.push(rem[bi]);cur=markers[rem[bi]].ll;rem.splice(bi,1);}
    return ord;
  }
  function drawProv(){
    clearRoute(); lastResult=null;
    if(!stops.length){info(depLL?'Sélectionne des arrêts puis « Calculer ».':'');return;}
    var ord=nnOrder(), pts=[];
    if(depLL)pts.push(depLL);
    ord.forEach(function(i){pts.push(markers[i].ll);});
    if(arrLL)pts.push(arrLL); else if(depLL)pts.push(depLL);
    if(pts.length>=2) provLine=L.polyline(pts,{color:'#6a1b9a',weight:2,dashArray:'6,6',opacity:0.8}).addTo(circLayer);
    var tot=0; for(var k=1;k<pts.length;k++) tot+=pts[k-1].distanceTo(pts[k]);
    info('Aperçu vol d\'oiseau : '+stops.length+' arrêt(s), ~'+(tot/1000).toFixed(1)+' km. Clique « Calculer » pour le trajet routier réel.');
  }

  // --- appels IGN ---
  function legRaw(a,b,attempt){
    var p=new URLSearchParams({resource:'bdtopo-osrm',profile:'car',optimization:crit(),start:a.lng+','+a.lat,end:b.lng+','+b.lat});
    if(avoid()) p.set('constraints', JSON.stringify({constraintType:'banned',key:'waytype',operator:'=',value:'autoroute'}));
    return fetch(ITI+'?'+p.toString())
      .then(function(r){ if(!r.ok) throw new Error('http '+r.status); return r.json(); })
      .then(function(o){ var v=(crit()==='fastest'?o.duration:o.distance); if(typeof v!=='number'||!isFinite(v)) throw new Error('no route'); return v; })
      .catch(function(){ if(attempt<5){ return new Promise(function(res){setTimeout(res,500*attempt);}).then(function(){return legRaw(a,b,attempt+1);}); } return null; });
  }
  function legCost(a,b){ if(a.distanceTo(b)<40) return Promise.resolve(0); return legRaw(a,b,1); }
  function fullRoute(a,b,inters){
    var p=new URLSearchParams({resource:'bdtopo-osrm',profile:'car',optimization:crit(),start:a.lng+','+a.lat,end:b.lng+','+b.lat,geometryFormat:'geojson'});
    if(inters.length) p.set('intermediates', inters.map(function(ll){return ll.lng+','+ll.lat;}).join('|'));
    if(avoid()) p.set('constraints', JSON.stringify({constraintType:'banned',key:'waytype',operator:'=',value:'autoroute'}));
    return fetch(ITI+'?'+p.toString()).then(function(r){return r.json();});
  }
  function pLimit(tasks,limit){
    return new Promise(function(resolve){
      var idx=0, done=0, res=[]; if(!tasks.length){resolve(res);return;}
      function launch(){
        if(idx>=tasks.length) return;
        var cur=idx++;
        tasks[cur]().then(function(v){res[cur]=v;}).catch(function(){res[cur]=null;}).then(function(){
          done++; if(done===tasks.length) resolve(res); else launch();
        });
      }
      for(var i=0;i<Math.min(limit,tasks.length);i++) launch();
    });
  }
  // --- TSP ---
  function permutations(a){ if(a.length<=1) return [a.slice()]; var r=[]; a.forEach(function(v,i){ permutations(a.slice(0,i).concat(a.slice(i+1))).forEach(function(p){r.push([v].concat(p));}); }); return r; }
  function pathCost(M,ord,n){ if(!ord.length) return M[0][n-1]; var c=M[0][ord[0]]; if(c==null)return Infinity; for(var k=1;k<ord.length;k++){var d=M[ord[k-1]][ord[k]]; if(d==null)return Infinity; c+=d;} var e=M[ord[ord.length-1]][n-1]; if(e==null)return Infinity; return c+e; }
  function solveTSP(M,n){
    var mids=[]; for(var i=1;i<n-1;i++)mids.push(i);
    if(mids.length<=1) return mids;
    if(mids.length<=8){ var best=null,bc=Infinity; permutations(mids).forEach(function(p){var c=pathCost(M,p,n); if(c<bc){bc=c;best=p;}}); return best; }
    var cur=0, rem=mids.slice(), ord=[];
    while(rem.length){var bi=0,bd=Infinity;rem.forEach(function(v,k){var d=M[cur][v]; if(d!=null&&d<bd){bd=d;bi=k;}});ord.push(rem[bi]);cur=rem[bi];rem.splice(bi,1);}
    var imp=true; while(imp){imp=false; for(var i=0;i<ord.length-1;i++)for(var j=i+1;j<ord.length;j++){var no=ord.slice(0,i).concat(ord.slice(i,j+1).reverse(),ord.slice(j+1)); if(pathCost(M,no,n)<pathCost(M,ord,n)){ord=no;imp=true;}}}
    return ord;
  }

  function computeReal(){
    if(!depLL){info('Définis d\'abord un départ.');return;}
    if(!stops.length){info('Ajoute au moins un arrêt.');return;}
    var arr=arrLL||depLL;
    var nodes=[depLL].concat(stops.map(function(i){return markers[i].ll;})).concat([arr]);
    var n=nodes.length;
    var pairs=[]; for(var i=0;i<n;i++)for(var j=i+1;j<n;j++)pairs.push([i,j]);
    var M=[]; for(var i=0;i<n;i++){M.push([]);for(var j=0;j<n;j++)M[i][j]=(i===j?0:null);}
    var done=0; info('Calcul routier… 0/'+pairs.length);
    var tasks=pairs.map(function(pr){return function(){return legCost(nodes[pr[0]],nodes[pr[1]]).then(function(c){done++; info('Calcul routier… '+done+'/'+pairs.length); M[pr[0]][pr[1]]=c; M[pr[1]][pr[0]]=c;});};});
    pLimit(tasks,3).then(function(){
      var est=0;
      for(var i=0;i<n;i++)for(var j=i+1;j<n;j++){
        if(M[i][j]==null){ var d=nodes[i].distanceTo(nodes[j])*1.3; var v=(crit()==='fastest'? d/13.9 : d); M[i][j]=v; M[j][i]=v; est++; }
      }
      var order=solveTSP(M,n);
      var interLLs=order.map(function(idx){return nodes[idx];});
      var orderedStops=order.map(function(idx){return stops[idx-1];});
      info('Tracé de l\'itinéraire…');
      fullRoute(depLL,arr,interLLs).then(function(fr){
        if(!fr||!fr.geometry){info('Itinéraire indisponible (réessaie).');return;}
        stops=orderedStops; renderStops(); renderCand();
        drawReal(fr, orderedStops, est?(' · '+est+' tronçon(s) estimé(s) à vol d\'oiseau'):'');
      }).catch(function(){info('Erreur de tracé — réessaie.');});
    });
  }
  // construit une couche Leaflet pour un circuit (polyligne + arrêts numérotés + D/A)
  function stopNumIcon(color,n){return L.divIcon({className:'',iconSize:[20,20],iconAnchor:[10,10],html:'<div class="stopmk" style="background:'+color+'">'+n+'</div>'});}
  function buildRouteLayer(route, clickable, includeDepArr){
    var lg=L.layerGroup();
    if(route.latlngs&&route.latlngs.length>1) L.polyline(route.latlngs,{color:route.color,weight:4,opacity:0.9}).addTo(lg);
    (route.stops||[]).forEach(function(st){
      var mk=L.marker([st.lat,st.lng],{icon:stopNumIcon(route.color,st.n),zIndexOffset:900}).bindTooltip(st.n+'. '+(st.nom||''));
      if(clickable && st.i!=null){ mk.on('click',function(){ stops=stops.filter(function(x){return x!==st.i;}); renderStops(); renderCand(); drawProv(); info('Arrêt retiré — reclique « Calculer » pour recalculer.'); }); }
      mk.addTo(lg);
    });
    if(includeDepArr){
      if(route.dep) L.marker([route.dep.lat,route.dep.lng],{icon:mkIcon('depmk','D'),zIndexOffset:1000}).addTo(lg);
      if(route.arr) L.marker([route.arr.lat,route.arr.lng],{icon:mkIcon('arrmk','A'),zIndexOffset:1000}).addTo(lg);
    }
    return lg;
  }
  function drawReal(fr, orderedStops, note){
    clearRoute();
    var latlngs=fr.geometry.coordinates.map(function(c){return [c[1],c[0]];});
    var stopsData=orderedStops.map(function(di,k){var ll=markers[di].ll;return {lat:ll.lat,lng:ll.lng,n:k+1,nom:DATA[di].nom,i:di};});
    activeRoute={color:ACTIVE, latlngs:latlngs, stops:stopsData, distance:fr.distance, duration:fr.duration,
      dep:depLL?{lat:depLL.lat,lng:depLL.lng}:null, arr:(arrLL||depLL)?{lat:(arrLL||depLL).lat,lng:(arrLL||depLL).lng}:null, name:'(en cours)'};
    activeLayer=buildRouteLayer(activeRoute, true, false).addTo(circLayer);   // D/A déjà affichés via depMk/arrMk
    try{ map.fitBounds(L.polyline(latlngs).getBounds().pad(0.12)); }catch(e){}
    var km=(fr.distance/1000).toFixed(1), mn=Math.round(fr.duration/60);
    lastResult={distance:fr.distance, duration:fr.duration, latlngs:latlngs, stops:stopsData, dep:activeRoute.dep, arr:activeRoute.arr};
    info('Circuit : '+orderedStops.length+' arrêt(s) · '+km+' km · ~'+mn+' min'+(avoid()?' · évite autoroutes':'')+' · '+(crit()==='fastest'?'plus rapide':'plus court')+(note||'')+'. Clique un arrêt (n°) pour le retirer.');
  }
  // rendu des circuits affichés sur le canevas d'export (appelé par composeMapCanvas)
  function drawCircuitsOnCanvas(ctx,s){
    var routes=[]; if(activeRoute)routes.push(activeRoute);
    Object.keys(shownSaved).forEach(function(k){routes.push(shownSaved[k].route);});
    var labels=[];
    routes.forEach(function(rt){
      if(rt.latlngs&&rt.latlngs.length>1){
        ctx.beginPath();
        rt.latlngs.forEach(function(ll,i){var p=map.latLngToContainerPoint(L.latLng(ll[0],ll[1]));if(i===0)ctx.moveTo(p.x*s,p.y*s);else ctx.lineTo(p.x*s,p.y*s);});
        ctx.strokeStyle=rt.color; ctx.lineWidth=4*s; ctx.lineJoin='round'; ctx.globalAlpha=0.9; ctx.stroke(); ctx.globalAlpha=1;
      }
      (rt.stops||[]).forEach(function(st){
        var p=map.latLngToContainerPoint(L.latLng(st.lat,st.lng)), X=p.x*s, Y=p.y*s;
        ctx.beginPath();ctx.arc(X,Y,10*s,0,2*Math.PI);ctx.fillStyle=rt.color;ctx.fill();ctx.lineWidth=1.5*s;ctx.strokeStyle='#fff';ctx.stroke();
        ctx.fillStyle='#fff';ctx.font='bold '+(11*s)+'px sans-serif';ctx.textAlign='center';ctx.textBaseline='middle';ctx.fillText(String(st.n),X,Y);
        if(st.nom) labels.push({x:X, y0:Y, color:rt.color, text:(st.nom.length>NAME_MAX? st.nom.slice(0,NAME_MAX-1)+'…' : st.nom)});
      });
      function badge(pt,txt,col){if(!pt)return;var p=map.latLngToContainerPoint(L.latLng(pt.lat,pt.lng));
        ctx.beginPath();ctx.arc(p.x*s,p.y*s,11*s,0,2*Math.PI);ctx.fillStyle=col;ctx.fill();ctx.lineWidth=1.5*s;ctx.strokeStyle='#fff';ctx.stroke();
        ctx.fillStyle='#fff';ctx.font='bold '+(12*s)+'px sans-serif';ctx.textAlign='center';ctx.textBaseline='middle';ctx.fillText(txt,p.x*s,p.y*s);}
      badge(rt.dep,'D','#1b5e20'); badge(rt.arr,'A','#b71c1c');
    });
    // placement des étiquettes de noms sans chevauchement
    ctx.font='bold '+(10*s)+'px sans-serif';
    labels.forEach(function(l){ l.w=ctx.measureText(l.text).width+8*s; l.h=14*s; });
    function overlap(a,b){ return !(a.bx+a.w<b.bx || b.bx+b.w<a.bx || a.by+a.h<b.by || b.by+b.h<a.by); }
    var cand=[-30,-47,-64,-81,-98,16,33,50], placed=[];
    labels.forEach(function(l){
      var chosen=cand[0];
      for(var ci=0;ci<cand.length;ci++){
        l.bx=l.x-l.w/2; l.by=l.y0+cand[ci]*s; chosen=cand[ci];
        var free=true; for(var i=0;i<placed.length;i++){ if(overlap(l,placed[i])){free=false;break;} }
        if(free) break;
      }
      l.bx=l.x-l.w/2; l.by=l.y0+chosen*s; placed.push(l);
    });
    labels.forEach(function(l){
      roundRectPath(ctx,l.bx,l.by,l.w,l.h,3*s);
      ctx.fillStyle='rgba(255,255,255,0.92)'; ctx.fill(); ctx.lineWidth=1*s; ctx.strokeStyle=l.color; ctx.stroke();
      ctx.fillStyle='#222'; ctx.font='bold '+(10*s)+'px sans-serif'; ctx.textAlign='center'; ctx.textBaseline='middle'; ctx.fillText(l.text, l.bx+l.w/2, l.by+l.h/2);
    });
  }
  window.__drawCircuits=drawCircuitsOnCanvas;
  window.__circuitList=function(){
    var a=[]; if(activeRoute) a.push({name:activeRoute.name, color:activeRoute.color, distance:activeRoute.distance});
    Object.keys(shownSaved).forEach(function(k){var r=shownSaved[k].route; a.push({name:r.name, color:r.color, distance:r.distance});});
    return a;
  };

  // --- persistance ---
  function loadSaved(){ try{return JSON.parse(localStorage.getItem(LS)||'[]');}catch(e){return [];} }
  function storeSaved(a){ try{localStorage.setItem(LS,JSON.stringify(a));}catch(e){info('Stockage navigateur indisponible — utilise l\'export JSON.');} }
  function savedToRoute(c,color){
    return {color:color, latlngs:c.latlngs||[], distance:c.distance, duration:c.duration,
      stops:(c.stops||[]).map(function(s){return {lat:s.lat,lng:s.lng,n:s.n,nom:s.nom,i:s.i};}),
      dep:c.depLL||null, arr:c.arrLL||null, name:c.name};
  }
  function toggleSavedDisplay(idx,on){
    var list=loadSaved(), c=list[idx]; if(!c) return;
    if(on){
      if(shownSaved[idx]) return;
      if(!c.latlngs||!c.latlngs.length){info('Ce circuit n\'a pas de tracé enregistré (recalcule-le puis ré-enregistre).');return;}
      var color=PALETTE[idx % PALETTE.length];
      var route=savedToRoute(c,color);
      var layer=buildRouteLayer(route,false,true).addTo(circLayer);
      shownSaved[idx]={layer:layer, route:route};
    } else if(shownSaved[idx]){ circLayer.removeLayer(shownSaved[idx].layer); delete shownSaved[idx]; }
  }
  function renderSaved(){
    var box=$('cSaved'); box.innerHTML=''; var list=loadSaved();
    if(!list.length){box.innerHTML='<div class="mini" style="padding:4px">Aucun circuit enregistré.</div>';return;}
    list.forEach(function(c,idx){
      var color=PALETTE[idx % PALETTE.length];
      var d=document.createElement('div'); d.className='it';
      var left=document.createElement('span'); left.style.cssText='display:flex;align-items:center;gap:3px';
      var cb=document.createElement('input'); cb.type='checkbox'; cb.checked=!!shownSaved[idx]; cb.title='Afficher sur la carte';
      cb.onchange=function(){ toggleSavedDisplay(idx,cb.checked); };
      var sw=document.createElement('span'); sw.style.cssText='display:inline-block;width:10px;height:10px;border-radius:2px;background:'+color;
      var nm=document.createElement('span'); nm.textContent=c.name;
      left.appendChild(cb); left.appendChild(sw); left.appendChild(nm);
      var right=document.createElement('span'); right.className='mini';
      right.innerHTML=(c.distance?(c.distance/1000).toFixed(0)+' km ':'')+'<span class="x" title="Éditer" style="color:#1565c0">✎</span> <span class="x" title="Supprimer">✕</span>';
      var b=right.querySelectorAll('.x');
      b[0].onclick=function(ev){ev.stopPropagation(); loadForEdit(c);};
      b[1].onclick=function(ev){ev.stopPropagation();
        Object.keys(shownSaved).forEach(function(k){circLayer.removeLayer(shownSaved[k].layer);}); shownSaved={};
        var a=loadSaved(); a.splice(idx,1); storeSaved(a); renderSaved();};
      d.appendChild(left); d.appendChild(right); box.appendChild(d);
    });
  }
  function saveCircuit(){
    if(!lastResult||!lastResult.latlngs){info('Calcule le circuit avant de l\'enregistrer.');return;}
    var name=prompt('Nom du circuit :'); if(!name) return;
    var a=loadSaved();
    a.push({name:name, dep:$('cDep').value, arr:$('cArr').value,
      depLL:lastResult.dep, arrLL:lastResult.arr,
      stops:lastResult.stops.map(function(s){return {i:s.i,nom:s.nom,lat:s.lat,lng:s.lng,n:s.n};}),
      latlngs:lastResult.latlngs, crit:crit(), avoid:avoid(),
      distance:lastResult.distance, duration:lastResult.duration, at:Date.now()});
    storeSaved(a); renderSaved(); info('Circuit « '+name+' » enregistré.');
  }
  function loadForEdit(c){    // charge dans l'éditeur ET affiche le tracé réel (sans recalcul)
    $('cDep').value=c.dep||''; $('cArr').value=c.arr||'';
    depLL=c.depLL?L.latLng(c.depLL.lat,c.depLL.lng):null;
    arrLL=c.arrLL?L.latLng(c.arrLL.lat,c.arrLL.lng):null;
    if(depMk){circLayer.removeLayer(depMk);depMk=null;} if(arrMk){circLayer.removeLayer(arrMk);arrMk=null;}
    if(depLL) depMk=L.marker(depLL,{icon:mkIcon('depmk','D'),zIndexOffset:1000}).addTo(circLayer);
    if(arrLL) arrMk=L.marker(arrLL,{icon:mkIcon('arrmk','A'),zIndexOffset:1000}).addTo(circLayer);
    stops=(c.stops||[]).map(function(s){ var idx=DATA.findIndex(function(f){return f.nom===s.nom;}); return idx>=0?idx:s.i; }).filter(function(x){return x!=null && x>=0;});
    if(c.crit)$('cCrit').value=c.crit; $('cAvoid').checked=!!c.avoid;
    clearRoute();
    if(c.latlngs&&c.latlngs.length){
      var stopsData=stops.map(function(di,k){var ll=markers[di].ll;return {lat:ll.lat,lng:ll.lng,n:k+1,nom:DATA[di].nom,i:di};});
      activeRoute={color:ACTIVE, latlngs:c.latlngs, stops:stopsData, distance:c.distance, duration:c.duration, dep:c.depLL||null, arr:c.arrLL||null, name:c.name};
      activeLayer=buildRouteLayer(activeRoute,true,false).addTo(circLayer);
      lastResult={distance:c.distance,duration:c.duration,latlngs:c.latlngs,stops:stopsData,dep:c.depLL||null,arr:c.arrLL||null};
      try{ map.fitBounds(L.polyline(c.latlngs).getBounds().pad(0.12)); }catch(e){}
    } else drawProv();
    renderStops(); renderCand();
    info('Circuit « '+c.name+' » chargé (éditable). Modifie puis « Calculer » pour recalculer.');
  }
  function exportJSON(){
    var blob=new Blob([JSON.stringify(loadSaved(),null,2)],{type:'application/json'});
    var a=document.createElement('a'); a.href=URL.createObjectURL(blob); a.download='circuits_court-circuit.json';
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
  }
  function importJSON(file){
    var rd=new FileReader();
    rd.onload=function(){ try{ var arr=JSON.parse(rd.result); if(!Array.isArray(arr)) throw 0; storeSaved(loadSaved().concat(arr)); renderSaved(); info('Circuits importés ('+arr.length+').'); }catch(e){ info('Fichier JSON invalide.'); } };
    rd.readAsText(file);
  }

  // --- événements ---
  $('cDepGo').onclick=setDep;
  $('cDep').addEventListener('keydown',function(e){if(e.key==='Enter')setDep();});
  $('cArr').addEventListener('change',function(){setArr(false);});
  $('cArrReset').onclick=function(){$('cArr').value=$('cDep').value; setArr(false);};
  $('cName').addEventListener('input',renderCand);
  document.querySelectorAll('.cbf').forEach(function(x){x.addEventListener('change',renderCand);});
  $('cDist').addEventListener('input',renderCand);
  $('cType').addEventListener('change',function(){var v=this.value; if(v&&selTypes.indexOf(v)<0){selTypes.push(v);renderTypeChips();renderCand();} this.value='';});
  $('cCompute').onclick=computeReal;
  $('cClear').onclick=function(){stops=[];selTypes=[];renderTypeChips();renderStops();renderCand();clearRoute();info('Circuit effacé.');};
  $('cSave').onclick=saveCircuit;
  $('cExport').onclick=exportJSON;
  $('cImport').onclick=function(){$('cFile').click();};
  $('cFile').addEventListener('change',function(){ if(this.files&&this.files[0]) importJSON(this.files[0]); this.value=''; });

  renderTypeChips(); renderStops(); renderCand(); renderSaved();
})();
</script>
</body>
</html>"""

RULES_JS = json.dumps([[kws, e, lab] for (kws, e, lab) in RULES], ensure_ascii=False)
out = HTML.replace('__DATA__', DATA).replace('__CATS__', CATS).replace('__RULES__', RULES_JS)
path = '/sessions/optimistic-exciting-cori/mnt/Court-Circuit/carte_producteurs.html'
open(path,'w',encoding='utf-8').write(out)
print('written', path, '| feats', len(feats))
cats = sorted({c for f in feats for c in f['cats']})
print('catégories:', len(cats))
for c in cats: print(' -', c, '=', sum(1 for f in feats if c in f['cats']))
