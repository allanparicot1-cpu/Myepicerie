import React, { useState, useEffect, useRef, useMemo } from "react";
import * as XLSX from "xlsx";
import { ClipboardList, Search, Minus, Plus, Trash2, Upload, Copy, Share2, Check, History, Package } from "lucide-react";

// ─────────────────────────────────────────────────────────────
// Onglet « Commande » : préparation de la commande épicerie.
// Données partagées (Supabase, clé "commandeEpicerie") :
//   { lignes: [{ id, nom, min, c1, res, c2 }], historique: [{ id, date, auteur, lignes: [{ nom, qte }] }] }
// Delta = réserve + C-1 − mini ; C+1 suggérée = ce qu'il manque pour atteindre le mini.
// ─────────────────────────────────────────────────────────────

const num = (v) => {
  const n = parseInt(v, 10);
  return isNaN(n) ? 0 : n;
};
const delta = (l) => num(l.res) + num(l.c1) - num(l.min);
const suggestion = (l) => Math.max(0, -delta(l));
const stockPrevu = (l) => num(l.res) + num(l.c1) + num(l.c2);
const newId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

// Lit un tableau (lignes de cellules) et en sort [{ nom, min, c1 }]
// Le nom est le libellé de l'article : les colonnes « code article », « code barre », EAN… sont ignorées.
function lignesDepuisTableau(rows) {
  const propres = rows.map((r) => (r || []).map((c) => (c == null ? "" : String(c).trim()))).filter((r) => r.some((c) => c));
  if (!propres.length) return [];
  const estCode = (v) => /^\d{7,14}$/.test(v);
  const premiere = propres[0];
  const aEntete = premiere.length > 1 && isNaN(parseInt(premiere[1], 10)) && premiere.some((c) => /[a-zà-ÿ]/i.test(c)) && !premiere.some((c) => estCode(c));
  let iNom = -1, iMin = -1, iC1 = -1, debut = 0;
  if (aEntete) {
    debut = 1;
    const entete = premiere.map((c) => c.toLowerCase());
    const trouve = (re, exclure) => entete.findIndex((c) => re.test(c) && !(exclure && exclure.test(c)));
    const exclureCode = /code|ean|gtin|barre|r[ée]f/;
    iNom = trouve(/libell|d[ée]signation|nom|produit|article/, exclureCode);
    iMin = trouve(/mini|min\b|minimum/);
    iC1 = trouve(/c\s*-\s*1|c1|pr[ée]c[ée]dente|derni[èe]re/);
  }
  if (iNom < 0) {
    // sans en-tête (ou en-tête non reconnu) : première colonne qui contient surtout du texte, pas des codes
    const lignesDonnees = propres.slice(debut, debut + 30);
    const largeur = Math.max(...lignesDonnees.map((r) => r.length));
    for (let c = 0; c < largeur; c++) {
      const vals = lignesDonnees.map((r) => r[c] || "").filter(Boolean);
      const texte = vals.filter((v) => /[a-zà-ÿ]/i.test(v) && !estCode(v)).length;
      if (vals.length && texte / vals.length > 0.6) {
        iNom = c;
        break;
      }
    }
    if (iNom < 0) iNom = 0;
    if (!aEntete) {
      iMin = iNom + 1;
      iC1 = iNom + 2;
    }
  }
  const lire = (r, i) => (i >= 0 && r[i] !== undefined && r[i] !== "" ? num(r[i]) : null);
  return propres
    .slice(debut)
    .map((r) => ({ nom: r[iNom] || "", min: lire(r, iMin), c1: lire(r, iC1) }))
    .filter((l) => l.nom && !estCode(l.nom));
}

const W = 34;
const couper = (s, n) => (s.length > n ? s.slice(0, n - 1) + "…" : s);
const ligneTicket = (g, d) => {
  g = couper(g, W - d.length - 1);
  return g + " " + ".".repeat(Math.max(1, W - g.length - d.length - 2)) + " " + d;
};
const centre = (s) => " ".repeat(Math.max(0, Math.floor((W - s.length) / 2))) + s;

function texteTicket(lignes, auteur) {
  const d = new Date();
  const cmd = lignes.filter((l) => num(l.c2) > 0);
  const total = cmd.reduce((a, l) => a + num(l.c2), 0);
  const L = [
    centre("GRAND FRAIS"),
    centre("RAYON ÉPICERIE"),
    centre("BON DE COMMANDE C+1"),
    "",
    centre(d.toLocaleDateString("fr-FR") + " " + d.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })),
    auteur ? centre("Préparée par " + auteur) : "",
    "=".repeat(W),
  ].filter((x, i) => x !== "" || i === 3);
  if (cmd.length) cmd.forEach((l) => L.push(ligneTicket(l.nom, "x" + num(l.c2))));
  else L.push(centre("(rien à commander)"));
  L.push("-".repeat(W), ligneTicket("ARTICLES", String(cmd.length)), ligneTicket("TOTAL UNITÉS", String(total)), "=".repeat(W), "");
  L.push(centre("ÉTAT ESCOMPTÉ DU MAGASIN"), centre("stock prévu / mini"), "-".repeat(W));
  let ok = 0, ko = 0;
  lignes.filter((l) => l.min != null || l.res != null || l.c1 != null || l.c2 != null).forEach((l) => {
    const e = stockPrevu(l), m = num(l.min), dd = e - m;
    if (dd < 0) ko++; else ok++;
    L.push(ligneTicket(l.nom, e + "/" + m + (dd < 0 ? " -" + -dd : " OK")));
  });
  L.push("-".repeat(W), ligneTicket("Produits OK", String(ok)), ligneTicket("Sous le mini", String(ko)), "=".repeat(W), "", centre("Réserve + C-1 + C+1"));
  return L.join("\n");
}

export default function CommandeTab({ me, colors, commande, saveCommande, products = [] }) {
  const C = colors;
  const [lignes, setLignes] = useState(() => (commande && commande.lignes) || []);
  const historique = (commande && commande.historique) || [];
  const [vue, setVue] = useState("saisie");
  const [q, setQ] = useState("");
  const [seulementManques, setSeulementManques] = useState(false);
  const [msg, setMsg] = useState("");
  const [confirmeCloture, setConfirmeCloture] = useState(false);
  const [collage, setCollage] = useState("");
  const [modeImport, setModeImport] = useState("remplacer");
  const [nouveauNom, setNouveauNom] = useState("");
  const [nouveauMin, setNouveauMin] = useState("");
  const [rayonImport, setRayonImport] = useState("");
  const timer = useRef(null);
  const enAttente = useRef(null);
  const toutAjouteRef = useRef(!!(commande && commande.toutAjoute));
  const [limite, setLimite] = useState(60);

  // Si les données arrivent de Supabase après l'ouverture de l'onglet
  useEffect(() => {
    if (!enAttente.current && commande && commande.lignes) setLignes(commande.lignes);
  }, [commande]);

  // Par défaut, tous les produits de l'app sont dans la commande (une seule fois : les lignes supprimées ne reviennent pas).
  // Réparation : les lignes dont le « nom » n'est qu'un nombre (import fait avec la mauvaise colonne) sont retirées.
  useEffect(() => {
    if (!commande || enAttente.current) return;
    const base0 = commande.lignes || [];
    const estCorrompue = (l) => /^\d+$/.test(String(l.nom || "").trim());
    const corrompues = base0.some(estCorrompue);
    if (!corrompues && (toutAjouteRef.current || commande.toutAjoute)) return;
    if (!products.length) return;
    toutAjouteRef.current = true;
    const base = base0.filter((l) => !estCorrompue(l));
    const noms = new Set(base.map((l) => l.nom.toLowerCase()));
    const ajout = [];
    products.forEach((p) => {
      const nom = (p.nom || "").trim();
      if (!nom || noms.has(nom.toLowerCase())) return;
      noms.add(nom.toLowerCase());
      ajout.push({ id: newId(), nom, min: null, c1: null, res: null, c2: null });
    });
    const next = [...base, ...ajout];
    setLignes(next);
    persister(next, (commande && commande.historique) || [], true);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [commande, products]);

  // Sauvegarde différée : on n'écrit pas dans Supabase à chaque chiffre tapé
  const persister = (nextLignes, nextHisto = historique, immediat = false) => {
    enAttente.current = { lignes: nextLignes, historique: nextHisto, toutAjoute: toutAjouteRef.current };
    clearTimeout(timer.current);
    const ecrire = () => {
      const v = enAttente.current;
      enAttente.current = null;
      if (v) saveCommande(v);
    };
    if (immediat) ecrire();
    else timer.current = setTimeout(ecrire, 700);
  };
  useEffect(
    () => () => {
      clearTimeout(timer.current);
      if (enAttente.current) saveCommande(enAttente.current);
    },
    // eslint-disable-next-line react-hooks/exhaustive-deps
    []
  );

  const maj = (next, immediat = false) => {
    setLignes(next);
    persister(next, historique, immediat);
  };
  const champ = (id, f, v) => maj(lignes.map((l) => (l.id === id ? { ...l, [f]: v === "" ? null : Math.max(0, num(v)) } : l)));
  const pas = (id, s) =>
    maj(lignes.map((l) => (l.id === id ? { ...l, c2: Math.max(0, (l.c2 == null ? suggestion(l) : num(l.c2)) + s) } : l)));

  const flash = (t) => {
    setMsg(t);
    setTimeout(() => setMsg(""), 2800);
  };

  const visibles = useMemo(() => {
    const s = q.trim().toLowerCase();
    return lignes.filter((l) => (!s || l.nom.toLowerCase().includes(s)) && (!seulementManques || delta(l) < 0));
  }, [lignes, q, seulementManques]);

  const aCommander = lignes.filter((l) => num(l.c2) > 0);
  const totalUnites = aCommander.reduce((a, l) => a + num(l.c2), 0);
  const ticket = texteTicket(lignes, me && me.name);

  const copier = async (texte) => {
    try {
      await navigator.clipboard.writeText(texte);
      flash("Ticket copié ✓");
    } catch (e) {
      flash("Copie impossible : sélectionne le texte à la main.");
    }
  };
  const partager = async () => {
    try {
      await navigator.share({ title: "Commande épicerie", text: ticket });
    } catch (e) {}
  };

  const cloturer = () => {
    const entree = {
      id: newId(),
      date: new Date().toISOString(),
      auteur: (me && me.name) || "",
      lignes: aCommander.map((l) => ({ nom: l.nom, qte: num(l.c2) })),
    };
    const next = lignes.map((l) => ({ ...l, c1: num(l.c2), c2: null, res: null }));
    const histo = [entree, ...historique].slice(0, 30);
    setLignes(next);
    persister(next, histo, true);
    setConfirmeCloture(false);
    flash("Commande clôturée ✓");
  };

  const ajouterLignes = (nouvelles, remplacer) => {
    const base = remplacer ? [] : lignes;
    const noms = new Set(base.map((l) => l.nom.toLowerCase()));
    const ajout = nouvelles
      .filter((l) => !noms.has(l.nom.toLowerCase()))
      .map((l) => ({ id: newId(), nom: l.nom, min: l.min ?? null, c1: l.c1 ?? null, res: null, c2: null }));
    maj([...base, ...ajout], true);
    return ajout.length;
  };

  const importerCollage = () => {
    const rows = collage.split(/\r?\n/).map((ligne) => ligne.split(ligne.includes("\t") ? "\t" : ligne.includes(";") ? ";" : ","));
    const n = ajouterLignes(lignesDepuisTableau(rows), modeImport === "remplacer");
    setCollage("");
    flash(n + " produit(s) importé(s) ✓");
  };

  const importerFichier = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    try {
      const wb = XLSX.read(await f.arrayBuffer());
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false });
      const n = ajouterLignes(lignesDepuisTableau(rows), modeImport === "remplacer");
      flash(n + " produit(s) importé(s) depuis " + f.name + " ✓");
    } catch (err) {
      flash("Fichier illisible. Essaie un .xlsx ou un .csv.");
    }
  };

  const rayonsProduits = useMemo(() => {
    const s = new Set();
    products.forEach((p) => (p.rayons && p.rayons.length ? p.rayons : p.rayon ? [p.rayon] : []).forEach((r) => s.add(r)));
    return [...s].sort((a, b) => a.localeCompare(b, "fr"));
  }, [products]);
  const importerTousProduits = () => {
    const liste = products.map((p) => ({ nom: (p.nom || "").trim() })).filter((p) => p.nom);
    const n = ajouterLignes(liste, false);
    flash(n + " produit(s) ajouté(s) ✓");
  };
  const importerDepuisProduits = () => {
    if (!rayonImport) return;
    const liste = products
      .filter((p) => (p.rayons && p.rayons.length ? p.rayons : p.rayon ? [p.rayon] : []).includes(rayonImport))
      .map((p) => ({ nom: p.nom }))
      .filter((p) => p.nom);
    const n = ajouterLignes(liste, false);
    flash(n + " produit(s) ajouté(s) depuis « " + rayonImport + " » ✓");
  };

  const carte = { background: C.card, border: "1px solid #EBEBEB", borderRadius: 16 };
  const champStyle = "w-full rounded-xl border border-gray-200 bg-gray-50 px-2 py-2 text-right text-base outline-none focus:border-gray-400";
  const btn = "rounded-xl px-4 py-2.5 text-sm font-semibold";

  return (
    <div className="pb-28">
      <div className="flex items-center gap-2 mb-1">
        <ClipboardList size={20} color={C.vert} />
        <h1 style={{ fontFamily: "'Poppins', sans-serif", color: C.ardoise }} className="text-xl font-bold">
          Commande épicerie
        </h1>
      </div>
      <p style={{ color: C.ardoise }} className="text-xs opacity-60 mb-4">
        {new Date().toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" })} · partagée avec l'équipe
      </p>

      <div className="flex gap-1 p-1 rounded-2xl mb-4" style={{ background: "#EBEBEB" }}>
        {[
          ["saisie", "Saisie"],
          ["ticket", "Ticket"],
          ["produits", "Produits"],
        ].map(([id, label]) => (
          <button
            key={id}
            onClick={() => setVue(id)}
            className="flex-1 py-2 rounded-xl text-sm font-semibold"
            style={{ background: vue === id ? C.card : "transparent", color: vue === id ? C.vert : "#717171" }}
          >
            {label}
          </button>
        ))}
      </div>

      {msg && (
        <div style={{ background: `${C.vertClair}18`, color: C.vertClair }} className="rounded-xl px-3 py-2 text-sm font-medium mb-3">
          {msg}
        </div>
      )}

      {vue === "saisie" && (
        <>
          <div className="flex gap-2 mb-2">
            <div className="flex-1 flex items-center gap-2 rounded-xl px-3" style={carte}>
              <Search size={16} color="#717171" />
              <input value={q} onChange={(e) => { setQ(e.target.value); setLimite(60); }} placeholder="Chercher un produit…" className="flex-1 py-2.5 text-base outline-none bg-transparent" />
            </div>
            <button
              onClick={() => setSeulementManques(!seulementManques)}
              className={btn}
              style={{ background: seulementManques ? C.vert : C.card, color: seulementManques ? "#fff" : C.ardoise, border: "1px solid #EBEBEB" }}
            >
              Sous le mini
            </button>
          </div>
          <button
            onClick={() => maj(lignes.map((l) => (l.c2 == null ? { ...l, c2: suggestion(l) } : l)))}
            className={btn + " w-full mb-2 flex items-center justify-center gap-2"}
            style={{ background: C.moutarde, color: "#222" }}
          >
            Remplir les C+1 suggérées
          </button>
          <p style={{ color: C.ardoise }} className="text-xs opacity-60 mb-3">
            Delta = réserve + C‑1 − mini. En rouge : il en manque. La suggestion C+1 apparaît en gris dans la case vide.
          </p>

          {visibles.length === 0 && (
            <div style={{ color: C.ardoise }} className="text-sm opacity-60 text-center py-10">
              {lignes.length ? "Aucun produit ne correspond." : "Aucun produit pour l'instant. Va dans « Produits » pour importer ta table."}
            </div>
          )}

          {visibles.slice(0, limite).map((l) => {
            const d = delta(l);
            return (
              <div key={l.id} className="p-3 mb-2.5" style={{ ...carte, borderLeft: d < 0 ? `5px solid ${C.moutarde}` : carte.border }}>
                <div style={{ color: C.ardoise }} className="font-semibold mb-2">
                  {l.nom}
                </div>
                <div className="grid grid-cols-3 sm:grid-cols-5 gap-2">
                  {[
                    ["res", "Réserve"],
                    ["min", "Mini"],
                    ["c1", "C‑1"],
                  ].map(([f, lab]) => (
                    <label key={f} className="flex flex-col gap-1 text-[11px] font-semibold" style={{ color: "#717171" }}>
                      {lab}
                      <input
                        type="number"
                        inputMode="numeric"
                        min="0"
                        value={l[f] ?? ""}
                        placeholder="0"
                        onChange={(e) => champ(l.id, f, e.target.value)}
                        className={champStyle}
                        style={{ color: C.ardoise }}
                      />
                    </label>
                  ))}
                  <div className="flex flex-col gap-1 text-[11px] font-semibold" style={{ color: "#717171" }}>
                    Delta
                    <div
                      className="rounded-xl py-2 text-center text-lg font-bold"
                      style={{ background: "#F7F7F7", color: d < 0 ? C.tomate : d > 0 ? C.vertClair : C.ardoise }}
                    >
                      {d > 0 ? "+" : ""}
                      {d}
                    </div>
                  </div>
                  <label className="col-span-2 sm:col-span-1 flex flex-col gap-1 text-[11px] font-semibold" style={{ color: "#717171" }}>
                    C+1 à commander
                    <div className="grid gap-1" style={{ gridTemplateColumns: "40px minmax(0,1fr) 40px" }}>
                      <button type="button" onClick={() => pas(l.id, -1)} className="rounded-xl border border-gray-200 flex items-center justify-center" aria-label="Moins">
                        <Minus size={16} color={C.ardoise} />
                      </button>
                      <input
                        type="number"
                        inputMode="numeric"
                        min="0"
                        value={l.c2 ?? ""}
                        placeholder={String(suggestion(l))}
                        onChange={(e) => champ(l.id, "c2", e.target.value)}
                        className="w-full rounded-xl px-1 py-2 text-center text-base font-bold outline-none"
                        style={{ background: `${C.vert}12`, color: C.ardoise }}
                      />
                      <button type="button" onClick={() => pas(l.id, 1)} className="rounded-xl border border-gray-200 flex items-center justify-center" aria-label="Plus">
                        <Plus size={16} color={C.ardoise} />
                      </button>
                    </div>
                  </label>
                </div>
              </div>
            );
          })}

          {visibles.length > limite && (
            <button onClick={() => setLimite(limite + 100)} className={btn + " w-full mb-2"} style={{ background: C.card, color: C.ardoise, border: "1px solid #EBEBEB" }}>
              Afficher plus ({visibles.length - limite} restants — ou utilise la recherche)
            </button>
          )}

          <div
            className="fixed left-0 right-0 z-20 px-4"
            style={{ bottom: 64 }}
          >
            <div className="max-w-2xl lg:max-w-4xl xl:max-w-5xl mx-auto flex items-center justify-between gap-3 rounded-2xl px-4 py-2.5 shadow-lg" style={{ background: C.ardoise, color: "#fff" }}>
              <div className="text-sm">
                <b>
                  {aCommander.length} produit{aCommander.length > 1 ? "s" : ""}
                </b>
                <span className="opacity-70"> · {totalUnites} unité{totalUnites > 1 ? "s" : ""} en C+1</span>
              </div>
              <button onClick={() => setVue("ticket")} className="rounded-xl px-3 py-2 text-sm font-semibold" style={{ background: C.vert, color: "#fff" }}>
                Voir le ticket
              </button>
            </div>
          </div>
        </>
      )}

      {vue === "ticket" && (
        <div className="flex flex-col items-center gap-4">
          <div
            className="w-full px-4 py-5 shadow-md"
            style={{ maxWidth: 400, background: "#FFFDF6", borderTop: "3px dashed #CFC8B4", borderBottom: "3px dashed #CFC8B4" }}
          >
            <pre style={{ fontFamily: "'Courier New', ui-monospace, monospace", fontSize: 14, lineHeight: 1.45, color: "#1a1a1a", whiteSpace: "pre-wrap", margin: 0 }}>{ticket}</pre>
          </div>
          <div className="flex flex-wrap justify-center gap-2">
            <button onClick={() => copier(ticket)} className={btn + " flex items-center gap-2"} style={{ background: C.vert, color: "#fff" }}>
              <Copy size={16} /> Copier
            </button>
            {typeof navigator !== "undefined" && navigator.share && (
              <button onClick={partager} className={btn + " flex items-center gap-2"} style={{ background: C.card, color: C.ardoise, border: "1px solid #EBEBEB" }}>
                <Share2 size={16} /> Partager
              </button>
            )}
            <button onClick={() => setConfirmeCloture(true)} className={btn + " flex items-center gap-2"} style={{ background: C.card, color: C.ardoise, border: "1px solid #EBEBEB" }}>
              <Check size={16} /> Clôturer la commande
            </button>
          </div>
          <p style={{ color: C.ardoise }} className="text-xs opacity-60 text-center max-w-sm">
            « Clôturer » archive cette commande, passe les C+1 en C‑1 et remet réserves et C+1 à zéro pour la suivante.
          </p>

          {historique.length > 0 && (
            <div className="w-full p-4" style={carte}>
              <div className="flex items-center gap-2 mb-2 font-semibold" style={{ color: C.ardoise }}>
                <History size={16} /> Commandes précédentes
              </div>
              {historique.map((h) => {
                const tot = h.lignes.reduce((a, x) => a + x.qte, 0);
                return (
                  <details key={h.id} className="border-t border-gray-100 py-2">
                    <summary className="text-sm cursor-pointer" style={{ color: C.ardoise }}>
                      {new Date(h.date).toLocaleDateString("fr-FR", { day: "numeric", month: "short" })} · {h.lignes.length} produits · {tot} unités
                      {h.auteur ? " · " + h.auteur : ""}
                    </summary>
                    <ul className="text-xs mt-1 pl-4" style={{ color: "#717171" }}>
                      {h.lignes.map((x, i) => (
                        <li key={i}>
                          {x.nom} — x{x.qte}
                        </li>
                      ))}
                    </ul>
                  </details>
                );
              })}
            </div>
          )}
        </div>
      )}

      {vue === "produits" && (
        <div className="flex flex-col gap-3">
          <div className="p-4" style={carte}>
            <div className="font-semibold mb-1" style={{ color: C.ardoise }}>
              Importer ma table
            </div>
            <p className="text-xs mb-3" style={{ color: "#717171" }}>
              Le nom du produit est pris dans la colonne « Libellé » (ou Nom / Désignation) ; le code article ou code-barres est ignoré. Mini et C‑1 sont facultatifs. Sans en-tête : Nom, Mini, C‑1 dans l'ordre.
            </p>
            <div className="flex gap-2 mb-3">
              {[
                ["remplacer", "Remplacer la liste"],
                ["ajouter", "Ajouter"],
              ].map(([id, lab]) => (
                <button
                  key={id}
                  onClick={() => setModeImport(id)}
                  className="flex-1 rounded-xl py-2 text-sm font-semibold"
                  style={{ background: modeImport === id ? `${C.vert}15` : "#F7F7F7", color: modeImport === id ? C.vert : "#717171" }}
                >
                  {lab}
                </button>
              ))}
            </div>
            <label className={btn + " w-full flex items-center justify-center gap-2 cursor-pointer mb-3"} style={{ background: C.vert, color: "#fff" }}>
              <Upload size={16} /> Choisir un fichier Excel ou CSV
              <input type="file" accept=".xlsx,.xls,.csv" onChange={importerFichier} className="hidden" />
            </label>
            <textarea
              value={collage}
              onChange={(e) => setCollage(e.target.value)}
              placeholder={"…ou colle tes lignes ici\nHuile d'olive 1L\t12\t6\nPâtes 500g\t24\t12"}
              className="w-full rounded-xl border border-gray-200 bg-gray-50 p-3 text-sm outline-none"
              style={{ minHeight: 110, fontFamily: "ui-monospace, monospace", color: C.ardoise }}
            />
            <button onClick={importerCollage} disabled={!collage.trim()} className={btn + " w-full mt-2"} style={{ background: C.ardoise, color: "#fff", opacity: collage.trim() ? 1 : 0.4 }}>
              Importer le texte collé
            </button>
          </div>

          {products.length > 0 && (
            <div className="p-4" style={carte}>
              <div className="font-semibold mb-1 flex items-center gap-2" style={{ color: C.ardoise }}>
                <Package size={16} /> Depuis les produits MyÉpicerie
              </div>
              <p className="text-xs mb-3" style={{ color: "#717171" }}>
                Ajoute d'un coup tous les produits, sans choisir de rayon (ceux déjà présents sont ignorés), ou ceux d'un rayon seulement.
              </p>
              <button onClick={importerTousProduits} className={btn + " w-full mb-3"} style={{ background: C.vert, color: "#fff" }}>
                Ajouter tous les produits ({products.length})
              </button>
              <button
                onClick={() => {
                  if (!window.confirm("Vider la liste de commande et la reconstruire avec tous les produits ? Les réserves, minis, C‑1 et C+1 saisis seront effacés.")) return;
                  const liste = [];
                  const vus = new Set();
                  products.forEach((p) => {
                    const nom = (p.nom || "").trim();
                    if (!nom || vus.has(nom.toLowerCase())) return;
                    vus.add(nom.toLowerCase());
                    liste.push({ id: newId(), nom, min: null, c1: null, res: null, c2: null });
                  });
                  maj(liste, true);
                  flash("Liste reconstruite : " + liste.length + " produits ✓");
                }}
                className={btn + " w-full mb-3"}
                style={{ background: C.card, color: C.tomate, border: "1px solid " + C.tomate + "66" }}
              >
                Vider et reconstruire la liste
              </button>
              {rayonsProduits.length > 0 && (
              <div className="flex gap-2">
                <select value={rayonImport} onChange={(e) => setRayonImport(e.target.value)} className="flex-1 rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5 text-base" style={{ color: C.ardoise }}>
                  <option value="">Choisir un rayon…</option>
                  {rayonsProduits.map((r) => (
                    <option key={r} value={r}>
                      {r}
                    </option>
                  ))}
                </select>
                <button onClick={importerDepuisProduits} disabled={!rayonImport} className={btn} style={{ background: C.vert, color: "#fff", opacity: rayonImport ? 1 : 0.4 }}>
                  Ajouter
                </button>
              </div>
              )}
            </div>
          )}

          <div className="p-4" style={carte}>
            <div className="font-semibold mb-2" style={{ color: C.ardoise }}>
              Ajouter un produit
            </div>
            <div className="flex gap-2">
              <input value={nouveauNom} onChange={(e) => setNouveauNom(e.target.value)} placeholder="Nom du produit" className="flex-1 rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5 text-base outline-none" style={{ color: C.ardoise }} />
              <input value={nouveauMin} onChange={(e) => setNouveauMin(e.target.value)} type="number" inputMode="numeric" placeholder="Mini" className="w-20 rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5 text-base outline-none" style={{ color: C.ardoise }} />
              <button
                onClick={() => {
                  if (!nouveauNom.trim()) return;
                  ajouterLignes([{ nom: nouveauNom.trim(), min: nouveauMin === "" ? null : num(nouveauMin), c1: null }], false);
                  setNouveauNom("");
                  setNouveauMin("");
                }}
                className={btn}
                style={{ background: C.vert, color: "#fff" }}
              >
                <Plus size={18} />
              </button>
            </div>
          </div>

          <div className="p-4" style={carte}>
            <div className="font-semibold mb-2" style={{ color: C.ardoise }}>
              Produits de la commande ({lignes.length})
            </div>
            {lignes.slice(0, 100).map((l) => (
              <div key={l.id} className="flex items-center gap-2 py-1.5 border-t border-gray-100">
                <input
                  value={l.nom}
                  onChange={(e) => maj(lignes.map((x) => (x.id === l.id ? { ...x, nom: e.target.value } : x)))}
                  className="flex-1 bg-transparent py-1 text-base outline-none"
                  style={{ color: C.ardoise }}
                />
                <button onClick={() => maj(lignes.filter((x) => x.id !== l.id), true)} className="w-10 h-10 flex items-center justify-center" aria-label={"Supprimer " + l.nom}>
                  <Trash2 size={16} color={C.tomate} />
                </button>
              </div>
            ))}
            {lignes.length > 100 && (
              <div className="text-xs text-center py-2" style={{ color: "#717171" }}>
                100 premiers produits sur {lignes.length} — utilise la recherche de l'onglet Saisie pour les autres.
              </div>
            )}
            {lignes.length === 0 && (
              <div className="text-sm text-center py-4" style={{ color: "#717171" }}>
                Aucun produit.
              </div>
            )}
          </div>
        </div>
      )}

      {confirmeCloture && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4" style={{ background: "rgba(0,0,0,0.45)" }}>
          <div className="p-5 max-w-sm w-full" style={{ ...carte, borderRadius: 20 }}>
            <div className="font-bold text-lg mb-1" style={{ color: C.ardoise }}>
              Clôturer la commande ?
            </div>
            <p className="text-sm mb-4" style={{ color: "#717171" }}>
              {aCommander.length} produit(s), {totalUnites} unité(s). Les C+1 deviennent C‑1, réserves et C+1 repartent à zéro.
            </p>
            <div className="flex gap-2">
              <button onClick={() => setConfirmeCloture(false)} className={btn + " flex-1"} style={{ background: "#F7F7F7", color: C.ardoise }}>
                Annuler
              </button>
              <button onClick={cloturer} className={btn + " flex-1"} style={{ background: C.vert, color: "#fff" }}>
                Clôturer
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
