import React, { useState, useEffect, useCallback, useRef } from "react";
import * as XLSX from "xlsx";
import { supabase } from "./supabaseClient";
import CommandeTab from "./CommandeTab.jsx";

const APP_VERSION = "v1.3";
import { BrowserMultiFormatReader } from "@zxing/browser";
import { Calendar, MessageSquare, CheckSquare, Users, Plus, X, AlertTriangle, ChevronLeft, ChevronRight, Check, Trash2, User, Repeat, Clock, Lock, Unlock, Wine, Search, MapPin, Grape, UtensilsCrossed, Package, Tag, Barcode, Pencil, Percent, Bell, Phone, ScanLine, CameraOff, Crown, ClipboardList, FileText, FileSpreadsheet, Printer, Home, TrendingUp, CalendarDays, History, ArrowLeftRight, Minus, Tags, Settings, UserPlus, ShoppingBasket, Palette, Layers, RefreshCw, Moon, Sun, Download } from "lucide-react";

const RAYONS = [
  "Apéros",
  "Asiatique",
  "Bocaux",
  "C1",
  "C2",
  "C3",
  "C4",
  "C5",
  "C6",
  "C7",
  "C8",
  "C9",
  "Cafés",
  "Cave",
  "Chips",
  "Confitures",
  "Épices",
  "Frigo",
  "Fruits secs",
  "Gâteaux",
  "Général",
  "Jus",
  "Pâtes",
  "Podium",
  "PPI",
  "Riz",
  "Sauces tomates",
  "Secs",
  "Stand",
  "TG1",
  "TG2",
  "Thons",
];

// RAYONS est mutée en place (pas réassignée) afin que tous les composants du fichier,
// qui lisent RAYONS directement, voient la liste à jour dès que le chef la modifie.
function applyRayonsList(list) {
  const sorted = [...list].sort((a, b) =>
    a.localeCompare(b, "fr", { sensitivity: "base" })
  );
  RAYONS.length = 0;
  RAYONS.push(...sorted);
}

function defaultPlanGrid() {
  const cols = 3;
  const rows = Math.max(1, Math.ceil(RAYONS.length / cols));
  const cells = {};
  RAYONS.forEach((r, i) => {
    const row = Math.floor(i / cols);
    const col = i % cols;
    cells[`${row}-${col}`] = r;
  });
  return { rows, cols, cells };
}

const JOURS = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"];

const ROLES = ["Employé", "Second", "Chef"];

const COLORS = {
  vert: "#FF385C",
  vertClair: "#00A699",
  creme: "#F7F7F7",
  ardoise: "#222222",
  moutarde: "#FFB400",
  tomate: "#C1291E",
  card: "#FFFFFF",
};

const DEFAULT_COLORS = { ...COLORS };
const COULEURS_PERSONNALISABLES = ["vert", "vertClair", "moutarde", "tomate"];

// COLORS est mutée en place (pas réassignée) afin que tous les composants du fichier,
// qui lisent COLORS.xxx directement, voient les couleurs à jour dès que le chef les modifie.
function applyColors(overrides) {
  COULEURS_PERSONNALISABLES.forEach((key) => {
    if (overrides && overrides[key]) {
      COLORS[key] = overrides[key];
    }
  });
}

// Couleurs de statut du Plan du magasin (fait / en cours / rien de fait), indépendantes
// des couleurs générales de l'app pour ne pas affecter boutons et accents ailleurs.
const PLAN_STATUS_COLORS = {
  fait: "#FF385C",
  partiel: "#FFB400",
  rien: "#C1291E",
};
const DEFAULT_PLAN_STATUS_COLORS = { ...PLAN_STATUS_COLORS };

function applyPlanStatusColors(overrides) {
  ["fait", "partiel", "rien"].forEach((key) => {
    if (overrides && overrides[key]) {
      PLAN_STATUS_COLORS[key] = overrides[key];
    }
  });
}

function uid() {
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

// Démarre le scan avec la caméra arrière (plus fiable sur iPhone), avec repli sur la caméra par défaut
async function demarrerScan(reader, videoEl, callback) {
  const essais = [
    { video: { facingMode: { ideal: "environment" }, width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false },
    { video: { facingMode: "environment" }, audio: false },
    { video: true, audio: false },
  ];
  let derniere = null;
  for (const c of essais) {
    try {
      if (videoEl) {
        videoEl.setAttribute("playsinline", "true");
        videoEl.setAttribute("muted", "true");
        videoEl.muted = true;
      }
      return await reader.decodeFromConstraints(c, videoEl, callback);
    } catch (e) {
      derniere = e;
      if (e && (e.name === "NotAllowedError" || e.name === "SecurityError")) break;
    }
  }
  throw derniere || new Error("camera");
}

function erreurCamera(e) {
  const n = (e && e.name) || "";
  if (n === "NotAllowedError" || n === "SecurityError")
    return "Caméra refusée. Sur iPhone : Réglages > Safari > Caméra > Autoriser (ou Réglages > MyÉpicerie), puis relance l'app.";
  if (n === "NotFoundError" || n === "OverconstrainedError") return "Aucune caméra trouvée sur cet appareil.";
  if (n === "NotReadableError") return "La caméra est utilisée par une autre app. Ferme-la puis réessaie.";
  return "Impossible d'accéder à la caméra (" + (n || "erreur") + "). Ferme puis rouvre l'app, ou saisis le code à la main.";
}

function normaliserTexte(t) {
  return String(t || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
}
// Recherche tolérante : sans accents, plusieurs mots dans n'importe quel ordre, code complet ou partiel
function produitCorrespond(p, recherche) {
  const q = normaliserTexte(recherche).trim();
  if (!q) return true;
  const ref = normaliserTexte(p.reference);
  const corps = normaliserTexte(`${p.nom || ""} ${p.origine || ""} ${p.reference || ""}`);
  if (/^\d+$/.test(q)) return ref.includes(q);
  return q.split(/\s+/).every((mot) => corps.includes(mot));
}

async function hashPassword(pwd) {
  const enc = new TextEncoder().encode(pwd);
  const buf = await crypto.subtle.digest("SHA-256", enc);
  return Array.from(new Uint8Array(buf))
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
}

function getWeekStart(offset = 0) {
  const now = new Date();
  const day = now.getDay();
  const diff = now.getDate() - (day === 0 ? 6 : day - 1) + offset * 7;
  const monday = new Date(now.setDate(diff));
  monday.setHours(0, 0, 0, 0);
  return monday;
}

function fmtDate(d) {
  return d.toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit" });
}

// Date locale au format AAAA-MM-JJ (toISOString donnerait la veille entre minuit et 1h-2h du matin, et décalerait les calculs de dates)
function dateKeyLocal(d) {
  const p = (n) => String(n).padStart(2, "0");
  return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
}
function todayKey() {
  return dateKeyLocal(new Date());
}

async function storageGet(key, shared) {
  try {
    if (!shared) {
      // La session de connexion ("me") ne doit pas survivre à une fermeture de l'app :
      // sessionStorage s'efface automatiquement à la fermeture de l'onglet/navigateur,
      // contrairement à localStorage qui persiste indéfiniment.
      const store = key === "me" ? sessionStorage : localStorage;
      const raw = store.getItem(key);
      return raw ? JSON.parse(raw) : null;
    }
    const { data, error } = await supabase.from("app_data").select("value").eq("key", key).maybeSingle();
    if (error) {
      signalerChargementEchoue(key, error.message || error.code || "erreur");
      return null;
    }
    if (!data) return null;
    return data.value;
  } catch (e) {
    signalerChargementEchoue(key, (e && e.message) || "réseau");
    return null;
  }
}
// Si la lecture de la base échoue, l'app croirait que tout est vide et pourrait écraser les vraies données.
// On bloque donc toute écriture tant que la base n'a pas pu être lue correctement.
function signalerChargementEchoue(key, message) {
  window.__chargementEchoue = true;
  window.dispatchEvent(new CustomEvent("save-error", { detail: { key, message: "LECTURE impossible : " + message } }));
}
// ---- Mode hors-ligne : modifications en attente, renvoyées automatiquement ----
function lireEnAttente() {
  try {
    return JSON.parse(localStorage.getItem("pendingSaves") || "{}") || {};
  } catch (e) {
    return {};
  }
}
function mettreEnAttente(key, value) {
  try {
    const p = lireEnAttente();
    p[key] = value;
    localStorage.setItem("pendingSaves", JSON.stringify(p));
    return true;
  } catch (e) {
    return false;
  }
}
let envoiEnCours = false;
async function renvoyerEnAttente() {
  if (envoiEnCours || window.__chargementEchoue) return 0;
  const p = lireEnAttente();
  const cles = Object.keys(p);
  if (cles.length === 0) return 0;
  envoiEnCours = true;
  let envoyes = 0;
  for (const k of cles) {
    try {
      const { error } = await supabase.from("app_data").upsert({ key: k, value: p[k] }, { onConflict: "key" });
      if (!error) {
        const cur = lireEnAttente();
        if (JSON.stringify(cur[k]) === JSON.stringify(p[k])) delete cur[k];
        try {
          localStorage.setItem("pendingSaves", JSON.stringify(cur));
        } catch (e) {}
        envoyes++;
      }
    } catch (e) {}
  }
  envoiEnCours = false;
  window.dispatchEvent(new CustomEvent("pending-update"));
  return envoyes;
}

// ---- Sauvegardes automatiques (copies dans la base, une par jour, 14 conservées) ----
const CLES_SAUVEGARDE = [
  "employees", "shifts", "tasks", "taskStatuses", "announcements", "requests", "wines", "products", "promos",
  "adminCode", "inventaires", "conges", "reappro", "rayonsList", "themeColors", "planGrid", "planStatusColors",
  "reapproHistory", "rayonGroups", "manques", "demandesApp", "standData", "commandeEpicerie", "casse", "livraisons",
];

async function creerSnapshot(auteur, cle) {
  if (window.__chargementEchoue) return { ok: false, raison: "base illisible" };
  const data = {};
  for (const k of CLES_SAUVEGARDE) {
    const v = await storageGet(k, true);
    if (v !== null && v !== undefined) data[k] = v;
  }
  if (window.__chargementEchoue) return { ok: false, raison: "lecture incomplète" };
  const nbProduits = Array.isArray(data.products) ? data.products.length : 0;
  const nbComptes = Array.isArray(data.employees) ? data.employees.length : 0;
  if (nbComptes === 0 && nbProduits === 0) return { ok: false, raison: "base vide, copie ignorée" };
  const snap = { cle, createdAt: new Date().toISOString(), by: auteur, nbProduits, nbComptes, data };
  const { error } = await supabase.from("app_data").upsert({ key: cle, value: snap }, { onConflict: "key" });
  if (error) return { ok: false, raison: error.message || "écriture refusée" };
  // on ne garde que les 14 plus récentes
  try {
    const { data: liste } = await supabase.from("app_data").select("key").like("key", "backup_%");
    const cles = (liste || []).map((r) => r.key).sort().reverse();
    for (const vieille of cles.slice(14)) {
      await supabase.from("app_data").delete().eq("key", vieille);
    }
  } catch (e) {}
  return { ok: true, snap };
}

async function sauvegardeAutoDuJour(auteur) {
  const cle = "backup_" + todayKey();
  try {
    if (localStorage.getItem("lastAutoBackup") === todayKey()) return null;
  } catch (e) {}
  const { data: existe } = await supabase.from("app_data").select("key").eq("key", cle).maybeSingle();
  if (existe) {
    try {
      localStorage.setItem("lastAutoBackup", todayKey());
    } catch (e) {}
    return null;
  }
  const r = await creerSnapshot(auteur, cle);
  if (r.ok) {
    try {
      localStorage.setItem("lastAutoBackup", todayKey());
    } catch (e) {}
  }
  return r;
}

async function storageSet(key, value, shared) {
  try {
    if (!shared) {
      const store = key === "me" ? sessionStorage : localStorage;
      store.setItem(key, JSON.stringify(value));
      return true;
    }
    if (window.__chargementEchoue) {
      window.dispatchEvent(
        new CustomEvent("save-error", {
          detail: { key, message: "la base n'a pas pu être lue, écriture bloquée pour protéger tes données" },
        })
      );
      return false;
    }
    let derniereErreur = null;
    for (let essai = 0; essai < 3; essai++) {
      try {
        const { error } = await supabase.from("app_data").upsert({ key, value }, { onConflict: "key" });
        if (!error) {
          try {
            const att = lireEnAttente();
            if (key in att) {
              delete att[key];
              localStorage.setItem("pendingSaves", JSON.stringify(att));
            }
          } catch (e) {}
          window.dispatchEvent(new CustomEvent("save-ok", { detail: { key } }));
          window.dispatchEvent(new CustomEvent("pending-update"));
          return true;
        }
        derniereErreur = error.message || error.code || "erreur";
      } catch (e) {
        derniereErreur = (e && e.message) || "réseau";
      }
      await new Promise((r) => setTimeout(r, 700 * (essai + 1)));
    }
    // Échec après 3 essais : on garde la modification sur l'appareil et on la renverra dès que le réseau revient
    if (mettreEnAttente(key, value)) {
      window.dispatchEvent(new CustomEvent("save-pending", { detail: { key } }));
      return false;
    }
    window.dispatchEvent(new CustomEvent("save-error", { detail: { key, message: String(derniereErreur) } }));
    return false;
  } catch (e) {
    window.dispatchEvent(new CustomEvent("save-error", { detail: { key, message: (e && e.message) || "erreur" } }));
    return false;
  }
}

function SaveErrorBanner() {
  const [err, setErr] = useState(null);
  const [enAttente, setEnAttente] = useState(Object.keys(lireEnAttente()).length);
  useEffect(() => {
    const onErr = (e) => setErr(e.detail);
    const onOk = (e) => setErr((cur) => (cur && cur.key === e.detail.key ? null : cur));
    const maj = () => setEnAttente(Object.keys(lireEnAttente()).length);
    const tenter = () => {
      renvoyerEnAttente();
    };
    window.addEventListener("save-error", onErr);
    window.addEventListener("save-ok", onOk);
    window.addEventListener("save-pending", maj);
    window.addEventListener("pending-update", maj);
    window.addEventListener("online", tenter);
    const t = setInterval(tenter, 20000);
    tenter();
    return () => {
      window.removeEventListener("save-error", onErr);
      window.removeEventListener("save-ok", onOk);
      window.removeEventListener("save-pending", maj);
      window.removeEventListener("pending-update", maj);
      window.removeEventListener("online", tenter);
      clearInterval(t);
    };
  }, []);
  return (
    <>
      {enAttente > 0 && !err && (
        <div
          onClick={() => renvoyerEnAttente()}
          style={{ background: "#FFB400", color: "#222" }}
          className="fixed top-0 left-0 right-0 z-[100] px-4 py-2 text-xs"
        >
          📶 Pas de connexion : {enAttente} modification{enAttente > 1 ? "s" : ""} gardée{enAttente > 1 ? "s" : ""} sur ton téléphone,
          envoyée{enAttente > 1 ? "s" : ""} automatiquement au retour du réseau. Ne ferme pas l'app avant (toucher pour réessayer).
        </div>
      )}
      {err && (
        <div
          onClick={() => window.location.reload()}
          style={{ background: "#C1291E", color: "#fff" }}
          className="fixed top-0 left-0 right-0 z-[100] px-4 py-3 text-xs"
        >
          ⚠ La sauvegarde de « {err.key} » a échoué : {err.message}. Les changements ne sont PAS enregistrés. Tes données ne sont pas
          effacées : ferme puis rouvre l'app avec une bonne connexion (toucher ici pour recharger).
        </div>
      )}
    </>
  );
}

function urlBase64ToUint8Array(base64String) {
  const padding = "=".repeat((4 - (base64String.length % 4)) % 4);
  const base64 = (base64String + padding).replace(/-/g, "+").replace(/_/g, "/");
  const rawData = atob(base64);
  const outputArray = new Uint8Array(rawData.length);
  for (let i = 0; i < rawData.length; i++) {
    outputArray[i] = rawData.charCodeAt(i);
  }
  return outputArray;
}

async function subscribeToPush(employeeName) {
  if (!("serviceWorker" in navigator) || !("PushManager" in window)) {
    return { ok: false, reason: "Les notifications push ne sont pas supportées sur ce navigateur." };
  }
  const vapidKey = import.meta.env.VITE_VAPID_PUBLIC_KEY;
  if (!vapidKey) {
    return { ok: false, reason: "Clé de notification manquante côté serveur." };
  }
  try {
    const permission = await Notification.requestPermission();
    if (permission !== "granted") {
      return { ok: false, reason: "Autorisation refusée." };
    }
    const registration = await navigator.serviceWorker.ready;
    let subscription = await registration.pushManager.getSubscription();
    if (!subscription) {
      subscription = await registration.pushManager.subscribe({
        userVisibleOnly: true,
        applicationServerKey: urlBase64ToUint8Array(vapidKey),
      });
    }
    const raw = subscription.toJSON();
    const { error } = await supabase.from("push_subscriptions").upsert(
      {
        employee_name: employeeName,
        endpoint: raw.endpoint,
        p256dh: raw.keys.p256dh,
        auth: raw.keys.auth,
      },
      { onConflict: "endpoint" }
    );
    if (error) return { ok: false, reason: "Impossible d'enregistrer l'abonnement." };
    return { ok: true };
  } catch (e) {
    return { ok: false, reason: "Impossible d'activer les notifications." };
  }
}

async function unsubscribeFromPush() {
  try {
    if (!("serviceWorker" in navigator)) return;
    const registration = await navigator.serviceWorker.ready;
    const subscription = await registration.pushManager.getSubscription();
    if (subscription) {
      await supabase.from("push_subscriptions").delete().eq("endpoint", subscription.endpoint);
      await subscription.unsubscribe();
    }
  } catch (e) {
    // rien à faire si ça échoue, l'utilisateur peut réessayer
  }
}

async function sendPushNotification({ title, body, targetNames, url }) {
  try {
    await fetch("/api/send-push", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ title, body, targetNames, url }),
    });
  } catch (e) {
    // notification best-effort : on n'interrompt jamais le flux principal si ça échoue
  }
}

const Etiquette = ({ children, accent = COLORS.vert, style = {}, className = "" }) => (
  <div
    className={`relative ${className}`}
    style={{
      background: COLORS.card,
      borderRadius: 16,
      border: "1px solid #EBEBEB",
      boxShadow: "0 1px 2px rgba(0,0,0,0.04), 0 2px 8px rgba(0,0,0,0.04)",
      ...style,
    }}
  >
    <div
      style={{
        position: "absolute",
        top: 12,
        right: 12,
        width: 8,
        height: 8,
        borderRadius: "50%",
        background: accent,
      }}
    />
    {children}
  </div>
);

function AppInner() {
  const [me, setMe] = useState(null);
  const [loading, setLoading] = useState(true);

  useEffect(() => {
    if (loading || !me || (me.role !== "Chef" && me.role !== "Second")) return;
    const t = setTimeout(() => {
      sauvegardeAutoDuJour(me.name).catch(() => {});
    }, 4000);
    return () => clearTimeout(t);
  }, [loading, me]);
  const [splashDone, setSplashDone] = useState(false);

  useEffect(() => {
    const t = setTimeout(() => setSplashDone(true), 1400);
    return () => clearTimeout(t);
  }, []);
  const [lastSeenTasksAt, setLastSeenTasksAt] = useState(null);
  const [tab, setTab] = useState("accueil");
  const [nameInput, setNameInput] = useState("");
  const [roleInput, setRoleInput] = useState("Employé");
  const [signupCodeInput, setSignupCodeInput] = useState("");
  const [passwordInput, setPasswordInput] = useState("");
  const [passwordConfirm, setPasswordConfirm] = useState("");
  const [loginError, setLoginError] = useState("");
  const [authMode, setAuthMode] = useState("login");

  const [employees, setEmployees] = useState([]);
  const [shifts, setShifts] = useState([]);
  const [tasks, setTasks] = useState([]);
  const [taskStatuses, setTaskStatuses] = useState([]);
  const [announcements, setAnnouncements] = useState([]);
  const [weekOffset, setWeekOffset] = useState(0);
  const [planningView, setPlanningView] = useState("planning");
  const [autoOpenTaskForm, setAutoOpenTaskForm] = useState(false);
  const [showProfile, setShowProfile] = useState(false);
  const [showLegal, setShowLegal] = useState(false);
  const [forcePwd, setForcePwd] = useState(false);

  const [refreshing, setRefreshing] = useState(false);
  const [darkOn, setDarkOn] = useState(() => {
    try {
      return document.documentElement.classList.contains("dark-mode");
    } catch (e) {
      return false;
    }
  });
  const [showNotifs, setShowNotifs] = useState(false);
  const [inventoryMode, setInventoryMode] = useState(false);
  const [requests, setRequests] = useState([]);
  const [wines, setWines] = useState([]);
  const [products, setProducts] = useState([]);
  const [promos, setPromos] = useState([]);
  const [adminCode, setAdminCode] = useState(null);
  const [inventaires, setInventaires] = useState([]);
  const [conges, setConges] = useState([]);
  const [reappro, setReappro] = useState([]);
  const [reapproHistory, setReapproHistory] = useState([]);
  const [rayonGroups, setRayonGroups] = useState([]);
  const [manques, setManques] = useState([]);
  const [demandes, setDemandes] = useState([]);
  const [standData, setStandData] = useState({});
  const [commande, setCommande] = useState(null);
  const [casse, setCasse] = useState([]);
  const [livraisons, setLivraisons] = useState([]);
  const [showLivraisonGlobal, setShowLivraisonGlobal] = useState(false);
  const [showCasseGlobal, setShowCasseGlobal] = useState(false);
  const [showDdmGlobal, setShowDdmGlobal] = useState(false);
  const [rayonsVersion, setRayonsVersion] = useState(0);
  const [colorsVersion, setColorsVersion] = useState(0);
  const [planStatusColorsVersion, setPlanStatusColorsVersion] = useState(0);
  const [planGrid, setPlanGrid] = useState(null);
  const [showReapproGlobal, setShowReapproGlobal] = useState(false);
  const [showQuickAddGlobal, setShowQuickAddGlobal] = useState(false);
  const [showRepertoireGlobal, setShowRepertoireGlobal] = useState(false);

  useEffect(() => {
    (async () => {
      const savedMe = await storageGet("me", false);
      if (savedMe) setMe(savedMe);
      const savedLastSeenTasks = await storageGet("lastSeenTasksAt", false);
      if (savedLastSeenTasks) setLastSeenTasksAt(savedLastSeenTasks);
      const [emp, sh, tk, an, rq, ts, wn, pr, pm, ac, iv, cg, rp, rl, tc, pg, psc, rh, rg, mq, da, sd, ce, cs, lv] = await Promise.all([
        storageGet("employees", true),
        storageGet("shifts", true),
        storageGet("tasks", true),
        storageGet("announcements", true),
        storageGet("requests", true),
        storageGet("taskStatuses", true),
        storageGet("wines", true),
        storageGet("products", true),
        storageGet("promos", true),
        storageGet("adminCode", true),
        storageGet("inventaires", true),
        storageGet("conges", true),
        storageGet("reappro", true),
        storageGet("rayonsList", true),
        storageGet("themeColors", true),
        storageGet("planGrid", true),
        storageGet("planStatusColors", true),
        storageGet("reapproHistory", true),
        storageGet("rayonGroups", true),
        storageGet("manques", true),
        storageGet("demandesApp", true),
        storageGet("standData", true),
        storageGet("commandeEpicerie", true),
        storageGet("casse", true),
        storageGet("livraisons", true),
      ]);
      let empList = emp || [];
      // Réinitialisation unique de tous les mots de passe (y compris Admin) en « testa »
      if (empList.some((e) => e.mdpV !== 1)) {
        const hTesta = await hashPassword("testa");
        empList = empList.map((e) => (e.mdpV === 1 ? e : { ...e, pwdHash: hTesta, mdpV: 1 }));
        try {
          await storageSet("employees", empList, true);
        } catch (e) {}
      }
      if (empList.some((e) => e.telephone !== undefined)) {
        const cleaned = empList.map(({ telephone, ...reste }) => reste);
        setEmployees(cleaned);
        try {
          await storageSet("employees", cleaned, true);
        } catch (e) {}
      } else {
        setEmployees(empList);
      }
      setShifts(sh || []);
      setTasks(tk || []);
      setAnnouncements(an || []);
      setRequests(rq || []);
      setTaskStatuses(ts || []);
      setWines(wn || []);
      setProducts(pr || []);
      setPromos(pm || []);
      setAdminCode(ac || null);
      setInventaires(iv || []);
      setConges(cg || []);
      setReappro(rp || []);
      setReapproHistory(rh || []);
      setRayonGroups(rg || []);
      setManques(mq || []);
      setDemandes(da || []);
      setStandData(sd || {});
      setCommande(ce || { lignes: [], historique: [] });
      setCasse(cs || []);
      setLivraisons(lv || []);
      if (rl && rl.length > 0) {
        applyRayonsList(rl);
      } else {
        await storageSet("rayonsList", RAYONS, true);
      }
      setRayonsVersion((v) => v + 1);
      if (tc) {
        applyColors(tc);
      }
      setColorsVersion((v) => v + 1);
      setPlanGrid(pg && pg.rows ? pg : defaultPlanGrid());
      if (psc) {
        applyPlanStatusColors(psc);
      }
      setPlanStatusColorsVersion((v) => v + 1);
      setLoading(false);
    })();
  }, []);

  const saveEmployees = useCallback(async (next) => {
    setEmployees(next);
    await storageSet("employees", next, true);
  }, []);
  const saveEmployeeMode = useCallback(
    async (mode) => {
      if (!me) return;
      const next = employees.map((e) =>
        e.name.toLowerCase() === me.name.toLowerCase() ? { ...e, modeActuel: mode, modeDepuis: new Date().toISOString() } : e
      );
      setEmployees(next);
      await storageSet("employees", next, true);
    },
    [employees, me]
  );
  const saveShifts = useCallback(async (next) => {
    setShifts(next);
    await storageSet("shifts", next, true);
  }, []);
  const saveTasks = useCallback(async (next) => {
    setTasks(next);
    await storageSet("tasks", next, true);
  }, []);
  const saveTaskStatuses = useCallback(async (next) => {
    setTaskStatuses(next);
    await storageSet("taskStatuses", next, true);
  }, []);
  const saveAnnouncements = useCallback(async (next) => {
    setAnnouncements(next);
    await storageSet("announcements", next, true);
  }, []);

  const tasksRef = useRef(tasks);
  useEffect(() => {
    tasksRef.current = tasks;
  }, [tasks]);

  // Crée automatiquement une tâche "Vérifier DLC" pour chaque produit dont la DLC approche ou est dépassée
  useEffect(() => {
    if (loading) return;
    const today = todayKey();
    const produitsAVerifier = products.filter((p) => p.dlc && joursRestants(p.dlc, today) <= 3);
    if (produitsAVerifier.length === 0) return;
    const currentTasks = tasksRef.current;
    const nouvellesTaches = [];
    produitsAVerifier.forEach((p) => {
      const label = `Vérifier DLC : ${p.nom}`;
      const dejaCreee = currentTasks.some((t) => t.label === label && t.date === today);
      if (!dejaCreee) {
        const rayonsProduit = getProductRayons(p);
        nouvellesTaches.push({
          id: uid(),
          rayon: rayonsProduit[0] || RAYONS[0],
          label,
          type: "occasionnelle",
          date: today,
          heure: null,
          assignedTo: [],
          createdAt: new Date().toISOString(),
        });
      }
    });
    if (nouvellesTaches.length > 0) {
      saveTasks([...currentTasks, ...nouvellesTaches]);
    }
  }, [loading, products]);

  useEffect(() => {
    if (tab === "taches") {
      const now = new Date().toISOString();
      setLastSeenTasksAt(now);
      storageSet("lastSeenTasksAt", now, false);
    }
  }, [tab]);

  const nouvellesTachesCount = tasks.filter(
    (t) => t.createdAt && (!lastSeenTasksAt || new Date(t.createdAt) > new Date(lastSeenTasksAt))
  ).length;

  const saveRequests = useCallback(async (next) => {
    setRequests(next);
    await storageSet("requests", next, true);
  }, []);
  const saveWines = useCallback(async (next) => {
    setWines(next);
    await storageSet("wines", next, true);
  }, []);
  const saveProducts = useCallback(async (next) => {
    setProducts(next);
    await storageSet("products", next, true);
  }, []);
  const savePromos = useCallback(async (next) => {
    setPromos(next);
    await storageSet("promos", next, true);
  }, []);
  const saveAdminCode = useCallback(async (next) => {
    setAdminCode(next);
    await storageSet("adminCode", next, true);
  }, []);
  const saveInventaires = useCallback(async (next) => {
    setInventaires(next);
    await storageSet("inventaires", next, true);
  }, []);
  const saveConges = useCallback(async (next) => {
    setConges(next);
    await storageSet("conges", next, true);
  }, []);
  const saveReappro = useCallback(async (next) => {
    setReappro(next);
    await storageSet("reappro", next, true);
  }, []);
  const saveReapproHistory = useCallback(async (next) => {
    setReapproHistory(next);
    await storageSet("reapproHistory", next, true);
  }, []);
  const saveRayonGroups = useCallback(async (next) => {
    setRayonGroups(next);
    await storageSet("rayonGroups", next, true);
  }, []);
  const saveStandData = useCallback(async (next) => {
    setStandData(next);
    await storageSet("standData", next, true);
  }, []);
  const saveLivraisons = useCallback(async (next) => {
    setLivraisons(next);
    await storageSet("livraisons", next, true);
  }, []);
  const saveCasse = useCallback(async (next) => {
    setCasse(next);
    await storageSet("casse", next, true);
  }, []);
  const saveCommande = useCallback(async (next) => {
    setCommande(next);
    await storageSet("commandeEpicerie", next, true);
  }, []);
  const saveDemandes = useCallback(async (next) => {
    setDemandes(next);
    await storageSet("demandesApp", next, true);
  }, []);
  const saveManques = useCallback(async (next) => {
    setManques(next);
    await storageSet("manques", next, true);
  }, []);
  const saveRayonsList = useCallback(async (next) => {
    applyRayonsList(next);
    await storageSet("rayonsList", RAYONS, true);
    setRayonsVersion((v) => v + 1);
  }, []);
  const saveThemeColors = useCallback(async (overrides) => {
    applyColors(overrides);
    const toStore = {};
    COULEURS_PERSONNALISABLES.forEach((key) => {
      toStore[key] = COLORS[key];
    });
    await storageSet("themeColors", toStore, true);
    setColorsVersion((v) => v + 1);
  }, []);
  const savePlanStatusColors = useCallback(async (overrides) => {
    applyPlanStatusColors(overrides);
    await storageSet("planStatusColors", { ...PLAN_STATUS_COLORS }, true);
    setPlanStatusColorsVersion((v) => v + 1);
  }, []);
  const savePlanGrid = useCallback(async (next) => {
    setPlanGrid(next);
    await storageSet("planGrid", next, true);
  }, []);

  useEffect(() => {
    if (inventoryMode && !inventaires.some((iv) => iv.status === "en cours")) {
      setInventoryMode(false);
    }
  }, [inventoryMode, inventaires]);

  const existingEmployee = employees.find(
    (e) => e.name.toLowerCase() === nameInput.trim().toLowerCase()
  );

  const hasChef = employees.some((e) => e.role === "Chef");

  const handleLogin = async () => {
    setLoginError("");
    const name = nameInput.trim();
    if (!name || !passwordInput) {
      setLoginError("Prénom et mot de passe requis.");
      return;
    }
    if (authMode === "login" && !existingEmployee) {
      setLoginError("Aucun compte trouvé avec ce prénom. Crée un compte ci-dessous.");
      return;
    }
    if (authMode === "signup" && existingEmployee) {
      setLoginError("Ce prénom est déjà utilisé — connecte-toi plutôt.");
      return;
    }
    if (authMode === "signup" && roleInput !== "Employé") {
      const isBootstrapChef = roleInput === "Chef" && !hasChef;
      if (!isBootstrapChef) {
        if (!adminCode) {
          setLoginError("Aucun code chef n'a encore été généré. Demande au chef de le générer depuis son profil.");
          return;
        }
        if (signupCodeInput.trim() !== adminCode) {
          setLoginError("Code chef incorrect.");
          return;
        }
      }
    }
    try {
      const f = JSON.parse(localStorage.getItem("loginFails") || "{}");
      if (f && f.until && Date.now() < f.until) {
        setLoginError("Trop d'essais. Réessaie dans " + Math.ceil((f.until - Date.now()) / 60000) + " minute(s).");
        return;
      }
    } catch (e) {}
    const pwdHash = await hashPassword(passwordInput);

    if (existingEmployee) {
      // Compte existant : vérifier le mot de passe
      if (!existingEmployee.pwdHash) {
        // Compte créé avant l'ajout du mot de passe : on le protège maintenant
        const updated = employees.map((e) =>
          e.id === existingEmployee.id ? { ...e, pwdHash } : e
        );
        await saveEmployees(updated);
      } else if (existingEmployee.pwdHash !== pwdHash) {
        let f = { n: 0, until: 0 };
        try {
          f = JSON.parse(localStorage.getItem("loginFails") || "{}") || f;
        } catch (e) {}
        f.n = (f.n || 0) + 1;
        if (f.n >= 5) {
          f.until = Date.now() + 60000 * Math.min(f.n - 4, 10);
        }
        try {
          localStorage.setItem("loginFails", JSON.stringify(f));
        } catch (e) {}
        setLoginError(
          f.n >= 5
            ? "Trop d'essais. Réessaie dans " + Math.min(f.n - 4, 10) + " minute(s)."
            : "Mot de passe incorrect pour ce prénom."
        );
        return;
      } else {
        try {
          localStorage.removeItem("loginFails");
        } catch (e) {}
        if (passwordInput === "testa") setForcePwd(true);
      }
      const profile = { name: existingEmployee.name, rayon: existingEmployee.rayon, role: existingEmployee.role || "Employé" };
      setMe(profile);
      await storageSet("me", profile, false);
    } else {
      // Nouveau compte : demander confirmation du mot de passe
      if (passwordInput !== passwordConfirm) {
        setLoginError("Les deux mots de passe ne correspondent pas.");
        return;
      }
      const profile = { name, rayon: RAYONS[0], role: roleInput };
      await saveEmployees([...employees, { id: uid(), ...profile, pwdHash, mdpV: 1 }]);
      setMe(profile);
      await storageSet("me", profile, false);
    }
    setPasswordInput("");
    setPasswordConfirm("");
    setSignupCodeInput("");
  };

  const handleSwitchUser = async () => {
    setMe(null);
    sessionStorage.removeItem("me");
    setNameInput("");
    setPasswordInput("");
    setPasswordConfirm("");
    setLoginError("");
    setAuthMode("login");
    setRoleInput("Employé");
    setSignupCodeInput("");
  };

  if (loading || !splashDone) {
    return (
      <div style={{ background: COLORS.creme, minHeight: "100vh" }} className="flex flex-col items-center justify-center">
        <style>{FONT_IMPORT}</style>
        <div
          style={{ color: COLORS.vert, fontFamily: "'Poppins', sans-serif" }}
          className="text-5xl font-extrabold mb-2 text-center"
        >
          MyÉpicerie <span className="text-lg font-semibold opacity-60">2.17.0</span>
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-50 mb-6 text-center">
          Épicerie · La Seyne-sur-Mer — appli d'équipe
        </div>
        <div
          style={{ borderColor: `${COLORS.vert}33`, borderTopColor: COLORS.vert }}
          className="w-8 h-8 rounded-full border-4 animate-spin"
        />
      </div>
    );
  }

  if (!me) {
    return (
      <div style={{ background: COLORS.creme, minHeight: "100vh", fontFamily: "'Inter', sans-serif" }} className="flex flex-col items-center justify-center p-6">
        <style>{FONT_IMPORT}</style>

        <div
          style={{ color: COLORS.vert, fontFamily: "'Poppins', sans-serif" }}
          className="text-5xl font-extrabold mb-1 text-center"
        >
          MyÉpicerie <span className="text-lg font-semibold opacity-60">2.17.0</span>
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm mb-8 opacity-60 text-center">
          Épicerie · La Seyne-sur-Mer — appli d'équipe
        </div>

        <div style={{ background: COLORS.card, borderRadius: 16, maxWidth: 420, width: "100%" }} className="p-8 shadow-lg">
          <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-lg font-semibold mb-5">
            {authMode === "login" ? "Se connecter" : "Créer un compte"}
          </div>

          <label style={{ color: COLORS.ardoise }} className="text-sm font-medium block mb-1">
            Ton prénom
          </label>
          <input
            value={nameInput}
            onChange={(e) => setNameInput(e.target.value)}
            placeholder="Ex: Allan"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-4 outline-none focus:ring-2"
          />

          {authMode === "signup" && (
            <>
              <label style={{ color: COLORS.ardoise }} className="text-sm font-medium block mb-1">
                Ton poste
              </label>
              <select
                value={roleInput}
                onChange={(e) => {
                  setRoleInput(e.target.value);
                  setLoginError("");
                }}
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-full border rounded-lg px-3 py-2 mb-4 outline-none"
              >
                {ROLES.map((r) => (
                  <option key={r} value={r}>
                    {r}
                  </option>
                ))}
              </select>

              {roleInput !== "Employé" && !(roleInput === "Chef" && !hasChef) && (
                <>
                  <label style={{ color: COLORS.ardoise }} className="text-sm font-medium block mb-1">
                    Code chef
                  </label>
                  <input
                    value={signupCodeInput}
                    onChange={(e) => setSignupCodeInput(e.target.value)}
                    placeholder="Code à 6 chiffres"
                    style={{ borderColor: `${COLORS.vert}33` }}
                    className="w-full border rounded-lg px-3 py-2 mb-4 outline-none"
                  />
                </>
              )}
            </>
          )}

          <label style={{ color: COLORS.ardoise }} className="text-sm font-medium block mb-1">
            {authMode === "login" ? "Mot de passe" : "Choisis un mot de passe"}
          </label>
          <input
            type="password"
            value={passwordInput}
            onChange={(e) => setPasswordInput(e.target.value)}
            placeholder="••••••••"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-4 outline-none focus:ring-2"
            onKeyDown={(e) => e.key === "Enter" && authMode === "login" && handleLogin()}
          />

          {authMode === "signup" && (
            <>
              <label style={{ color: COLORS.ardoise }} className="text-sm font-medium block mb-1">
                Confirme le mot de passe
              </label>
              <input
                type="password"
                value={passwordConfirm}
                onChange={(e) => setPasswordConfirm(e.target.value)}
                placeholder="••••••••"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-full border rounded-lg px-3 py-2 mb-4 outline-none focus:ring-2"
                onKeyDown={(e) => e.key === "Enter" && handleLogin()}
              />
            </>
          )}

          {loginError && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-4 flex items-center gap-1">
              <AlertTriangle size={12} /> {loginError}
            </div>
          )}

          <button
            onClick={handleLogin}
            style={{ background: COLORS.vert }}
            className="w-full text-white rounded-lg py-2.5 font-medium hover:opacity-90 transition"
          >
            {authMode === "login" ? "Se connecter" : "Créer mon compte"}
          </button>

          <div style={{ color: COLORS.ardoise }} className="text-xs mt-4 opacity-50">
            Les données (planning, tâches, annonces) sont partagées avec toute l'équipe. Ton mot de passe protège seulement l'accès à ton nom.
          </div>
        </div>

        <div className="mt-6 text-sm text-center">
          {authMode === "login" ? (
            <span style={{ color: COLORS.ardoise }} className="opacity-70">
              Pas encore de compte ?{" "}
              <button
                onClick={() => {
                  setAuthMode("signup");
                  setLoginError("");
                }}
                style={{ color: COLORS.vert }}
                className="font-semibold underline decoration-dotted underline-offset-2"
              >
                Créer un compte
              </button>
            </span>
          ) : (
            <span style={{ color: COLORS.ardoise }} className="opacity-70">
              Déjà un compte ?{" "}
              <button
                onClick={() => {
                  setAuthMode("login");
                  setLoginError("");
                }}
                style={{ color: COLORS.vert }}
                className="font-semibold underline decoration-dotted underline-offset-2"
              >
                Se connecter
              </button>
            </span>
          )}
        </div>

        <button
          onClick={() => setShowLegal(true)}
          style={{ color: COLORS.ardoise }}
          className="mt-4 text-xs underline decoration-dotted underline-offset-2 opacity-60"
        >
          Mentions légales
        </button>
        {showLegal && <LegalModal onClose={() => setShowLegal(false)} />}
      </div>
    );
  }

  if (inventoryMode) {
    const activeSession = inventaires.find((iv) => iv.status === "en cours");
    if (activeSession) {
      return (
        <InventoryScanScreen
          me={me}
          products={products}
          session={activeSession}
          inventaires={inventaires}
          saveInventaires={saveInventaires}
          onExit={() => setInventoryMode(false)}
          setTab={setTab}
        />
      );
    }
  }

  const todayForNotifs = todayKey();
  const jourForNotifs = todayJour();
  const notifPromos = promos.filter(
    (p) => promoStatus(p, todayForNotifs) === "En cours" && joursRestants(p.dateFin, todayForNotifs) <= 2
  );
  const notifConges = me.role === "Chef" || me.role === "Second" ? conges.filter((c) => c.status === "En attente") : [];
  const notifTaches = tasks.filter(
    (t) =>
      t.assignedTo &&
      t.assignedTo.includes(me.name) &&
      isTaskActiveToday(t, todayForNotifs, jourForNotifs) &&
      !getTaskStatus(t, taskStatuses, todayForNotifs).done
  );
  const notifDdm =
    me.role === "Chef" || me.role === "Second"
      ? products.filter((p) => datesDdmProduit(p).some((d) => joursRestants(d.date, todayForNotifs) <= 2))
      : [];
  const notifStock = me.role === "Chef" || me.role === "Second" ? products.filter(produitSousSeuil) : [];
  const notifCount = notifPromos.length + notifConges.length + notifTaches.length + notifDdm.length + notifStock.length;

  return (
    <div style={{ background: COLORS.creme, minHeight: "100vh", fontFamily: "'Inter', sans-serif" }}>
      <style>{FONT_IMPORT}</style>
      <SaveErrorBanner />
      {forcePwd && (
        <ForcePasswordModal
          me={me}
          employees={employees}
          saveEmployees={saveEmployees}
          onDone={() => setForcePwd(false)}
          onLogout={() => {
            setForcePwd(false);
            handleSwitchUser();
          }}
        />
      )}
      <BackupReminder me={me} products={products} tasks={tasks} inventaires={inventaires} />
      <header style={{ background: "#FFFFFF", borderBottom: "1px solid #EBEBEB" }} className="sticky top-0 z-10 shadow-sm">
        <div className="max-w-2xl lg:max-w-4xl xl:max-w-5xl mx-auto">
        <div className="px-4 pt-4 pb-2 flex items-center justify-between">
          <button
            onClick={() => setTab("accueil")}
            style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }}
            className="text-xl font-bold"
          >
            MyÉpicerie
            <span style={{ fontFamily: "'Inter', sans-serif", color: "#717171" }} className="ml-1.5 text-[10px] font-medium align-middle">
              {APP_VERSION}
            </span>
          </button>
          <div className="flex items-center gap-3">
            <button
              onClick={() => {
                const next = !darkOn;
                setDarkMode(next);
                setDarkOn(next);
              }}
              aria-label={darkOn ? "Désactiver le mode sombre" : "Activer le mode sombre"}
            >
              {darkOn ? <Sun size={18} color={COLORS.ardoise} /> : <Moon size={18} color={COLORS.ardoise} />}
            </button>
            <button
              onClick={() => {
                if (refreshing) return;
                setRefreshing(true);
                // La session (nom, mode) est conservée : on recharge seulement la page pour récupérer
                // les dernières données et la dernière version de l'app, sans se reconnecter.
                setTimeout(() => window.location.reload(), 150);
              }}
              aria-label="Actualiser l'application"
            >
              <RefreshCw size={18} color={COLORS.ardoise} className={refreshing ? "animate-spin" : ""} />
            </button>
            <button onClick={() => setShowNotifs(!showNotifs)} className="relative" aria-label="Notifications">
              <Bell size={19} color={COLORS.ardoise} />
              {notifCount > 0 && (
                <span
                  style={{ background: COLORS.tomate }}
                  className="absolute -top-1.5 -right-1.5 text-white text-[9px] font-bold rounded-full w-4 h-4 flex items-center justify-center"
                >
                  {notifCount > 9 ? "9+" : notifCount}
                </span>
              )}
            </button>
            <button
              onClick={() => setShowProfile(true)}
              className="flex items-center gap-2 text-xs font-medium"
              style={{ color: COLORS.ardoise }}
            >
              {me.role === "Chef" && <Crown size={13} color={COLORS.moutarde} />}
              <span
                style={{ background: `${COLORS.vert}15`, color: COLORS.vert }}
                className="w-7 h-7 rounded-full flex items-center justify-center"
              >
                <User size={14} />
              </span>
              {me.name}
            </button>
          </div>
        </div>

        {showNotifs && (
          <div className="px-4 pb-3">
            <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-3 shadow-md">
              {notifCount === 0 ? (
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 text-center py-2">
                  Rien de nouveau pour l'instant
                </div>
              ) : (
                <>
                  {notifTaches.length > 0 && (
                    <button
                      onClick={() => {
                        setTab("taches");
                        setShowNotifs(false);
                      }}
                      className="w-full text-left flex items-center gap-2 py-1.5 text-xs"
                      style={{ color: COLORS.ardoise }}
                    >
                      <CheckSquare size={13} color={COLORS.vert} />
                      {notifTaches.length} tâche{notifTaches.length > 1 ? "s" : ""} qui t'{notifTaches.length > 1 ? "sont" : "est"} assignée
                      {notifTaches.length > 1 ? "s" : ""} aujourd'hui
                    </button>
                  )}
                  {notifPromos.length > 0 && (
                    <button
                      onClick={() => {
                        setTab("promos");
                        setShowNotifs(false);
                      }}
                      className="w-full text-left flex items-center gap-2 py-1.5 text-xs"
                      style={{ color: COLORS.ardoise }}
                    >
                      <Percent size={13} color={COLORS.tomate} />
                      {notifPromos.length} promo{notifPromos.length > 1 ? "s" : ""} se termine{notifPromos.length > 1 ? "nt" : ""} bientôt
                    </button>
                  )}
                  {notifDdm.length > 0 && (
                    <button
                      onClick={() => {
                        setTab("chefmaster");
                        setShowNotifs(false);
                      }}
                      className="w-full text-left flex items-center gap-2 py-1.5 text-xs"
                      style={{ color: COLORS.ardoise }}
                    >
                      <Clock size={13} color={COLORS.tomate} />
                      {notifDdm.length} produit{notifDdm.length > 1 ? "s" : ""} avec une DDM périmée ou à 2 jours (voir ChefMaster, onglet DDM)
                    </button>
                  )}
                  {notifStock.length > 0 && (
                    <button
                      onClick={() => {
                        setTab("chefmaster");
                        setShowNotifs(false);
                      }}
                      className="w-full text-left flex items-center gap-2 py-1.5 text-xs"
                      style={{ color: COLORS.ardoise }}
                    >
                      <Package size={13} color={COLORS.moutarde} />
                      {notifStock.length} produit{notifStock.length > 1 ? "s" : ""} sous le seuil de stock (ChefMaster, onglet Stock)
                    </button>
                  )}
                  {notifConges.length > 0 && (
                    <button
                      onClick={() => {
                        setTab("planning");
                        setPlanningView("conges");
                        setShowNotifs(false);
                      }}
                      className="w-full text-left flex items-center gap-2 py-1.5 text-xs"
                      style={{ color: COLORS.ardoise }}
                    >
                      <CalendarDays size={13} color={COLORS.moutarde} />
                      {notifConges.length} demande{notifConges.length > 1 ? "s" : ""} de congé en attente
                    </button>
                  )}
                </>
              )}
            </div>
          </div>
        )}
        <div style={{ color: COLORS.ardoise }} className="px-4 pb-2 text-xs opacity-50">
          {me.rayon}
        </div>
        <nav className="flex px-2 pb-2 gap-1 overflow-x-auto">
          {[
            { id: "accueil", label: "Accueil", icon: Home },
            { id: "planning", label: "Planning", icon: Calendar },
            { id: "promos", label: "Promos", icon: Percent },
            { id: "commande", label: "Commande", icon: ClipboardList },
            { id: "cave", label: "MyCave", icon: Wine },
            { id: "plan", label: "Plan", icon: MapPin },
            ...(me.role === "Chef" || me.role === "Second" ? [{ id: "chefmaster", label: "Chefmaster", icon: Settings }] : []),
          ].map((t) => (
            <button
              key={t.id}
              onClick={() => setTab(t.id)}
              className="flex-1 flex flex-col items-center gap-1 py-2 px-1 text-[11px] rounded-2xl transition shrink-0"
              style={{
                background: tab === t.id ? COLORS.vert : "transparent",
                color: tab === t.id ? "#ffffff" : "#717171",
                fontWeight: tab === t.id ? 600 : 500,
                minWidth: 64,
              }}
            >
              <t.icon size={16} />
              {t.label}
            </button>
          ))}
        </nav>
        </div>
      </header>

      <main className="p-4 max-w-2xl lg:max-w-4xl xl:max-w-5xl mx-auto pb-24">
        {tab === "accueil" && (
          <AccueilTab
            me={me}
            shifts={shifts}
            tasks={tasks}
            taskStatuses={taskStatuses}
            promos={promos}
            announcements={announcements}
            products={products}
            wines={wines}
            reappro={reappro}
            planGrid={planGrid}
            saveProducts={saveProducts}
            saveTasks={saveTasks}
            inventaires={inventaires}
            saveInventaires={saveInventaires}
            onEnterInventoryMode={() => setInventoryMode(true)}
            setTab={setTab}
            onQuickAddTask={() => {
              setAutoOpenTaskForm(true);
              setTab("taches");
            }}
            onOpenReappro={() => setShowReapproGlobal(true)}
            onOpenQuickAdd={() => setShowQuickAddGlobal(true)}
            onOpenRepertoire={() => setShowRepertoireGlobal(true)}
            onOpenReception={() => setShowLivraisonGlobal(true)}
            saveEmployeeMode={saveEmployeeMode}
            saveTaskStatuses={saveTaskStatuses}
            standData={standData}
            saveStandData={saveStandData}
          />
        )}
        {tab === "planning" && (
          <PlanningTab
            me={me}
            shifts={shifts}
            saveShifts={saveShifts}
            employees={employees}
            weekOffset={weekOffset}
            setWeekOffset={setWeekOffset}
            requests={requests}
            saveRequests={saveRequests}
            conges={conges}
            saveConges={saveConges}
            view={planningView}
            setView={setPlanningView}
            setTab={setTab}
          />
        )}
        {tab === "taches" && (
          <TachesTab
            me={me}
            tasks={tasks}
            saveTasks={saveTasks}
            taskStatuses={taskStatuses}
            saveTaskStatuses={saveTaskStatuses}
            employees={employees}
            autoOpenForm={autoOpenTaskForm}
            onAutoOpenHandled={() => setAutoOpenTaskForm(false)}
            rayonGroups={rayonGroups}
            inventaires={inventaires}
            saveInventaires={saveInventaires}
            onEnterInventoryMode={() => setInventoryMode(true)}
            products={products}
          />
        )}
        {tab === "produits" && (
          <ProduitsTab
            me={me}
            products={products}
            saveProducts={saveProducts}
            inventaires={inventaires}
            saveInventaires={saveInventaires}
            onEnterInventoryMode={() => setInventoryMode(true)}
            adminCode={adminCode}
            tasks={tasks}
            saveTasks={saveTasks}
            setTab={setTab}
            wines={wines}
            saveWines={saveWines}
            onOpenQuickAdd={() => setShowQuickAddGlobal(true)}
            onOpenRepertoire={() => setShowRepertoireGlobal(true)}
            onOpenCasse={() => setShowCasseGlobal(true)}
            onOpenDdm={() => setShowDdmGlobal(true)}
          />
        )}
        {tab === "promos" && <PromosTab me={me} promos={promos} savePromos={savePromos} products={products} />}
        {tab === "cave" && <CaveTab me={me} wines={wines} saveWines={saveWines} />}
        {tab === "commande" && (
          <CommandeTab me={me} colors={COLORS} commande={commande} saveCommande={saveCommande} products={products} />
        )}
        {tab === "plan" && (
          <PlanMagasinTab
            tasks={tasks}
            taskStatuses={taskStatuses}
            setTab={setTab}
            products={products}
            promos={promos}
            planGrid={planGrid}
          />
        )}
        {tab === "annonces" && (
          <AnnoncesTab me={me} announcements={announcements} saveAnnouncements={saveAnnouncements} adminCode={adminCode} />
        )}
        {tab === "chefmaster" && (me.role === "Chef" || me.role === "Second") && (
          <ChefMasterTab
            casse={casse}
            saveCasse={saveCasse}
            me={me}
            employees={employees}
            saveEmployees={saveEmployees}
            adminCode={adminCode}
            saveAdminCode={saveAdminCode}
            products={products}
            inventaires={inventaires}
            tasks={tasks}
            taskStatuses={taskStatuses}
            setTab={setTab}
            rayonsVersion={rayonsVersion}
            saveRayonsList={saveRayonsList}
            colorsVersion={colorsVersion}
            saveThemeColors={saveThemeColors}
            planGrid={planGrid}
            savePlanGrid={savePlanGrid}
            planStatusColorsVersion={planStatusColorsVersion}
            savePlanStatusColors={savePlanStatusColors}
            reapproHistory={reapproHistory}
            rayonGroups={rayonGroups}
            saveRayonGroups={saveRayonGroups}
            manques={manques}
            saveManques={saveManques}
            saveProducts={saveProducts}
            saveTasks={saveTasks}
            demandes={demandes}
            saveDemandes={saveDemandes}
            saveInventaires={saveInventaires}
          />
        )}
      </main>

      {["accueil", "promos", "cave", "produits", "taches"].includes(tab) && (
        <button
          onClick={() => setShowReapproGlobal(true)}
          style={{ background: COLORS.card, color: COLORS.vert, boxShadow: "0 2px 10px rgba(0,0,0,0.18)" }}
          className="fixed top-36 right-4 z-30 w-11 h-11 rounded-full flex items-center justify-center"
          aria-label="Liste de réapprovisionnement"
        >
          <ShoppingBasket size={19} />
        </button>
      )}

      {showReapproGlobal && (
        <ReapproModal
          me={me}
          reappro={reappro}
          saveReappro={saveReappro}
          products={products}
          reapproHistory={reapproHistory}
          saveReapproHistory={saveReapproHistory}
          manques={manques}
          saveManques={saveManques}
          onClose={() => setShowReapproGlobal(false)}
        />
      )}

      {showRepertoireGlobal && (
        <RepertoireScreen
          me={me}
          products={products}
          saveProducts={saveProducts}
          tasks={tasks}
          saveTasks={saveTasks}
          onExit={() => setShowRepertoireGlobal(false)}
        />
      )}

      {showDdmGlobal && (
        <div className="fixed inset-0 z-[60] overflow-y-auto" style={{ background: COLORS.creme }}>
          <div className="max-w-2xl mx-auto p-4">
            <div className="flex items-center justify-between mb-3">
              <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-lg font-semibold">
                Contrôle des DDM
              </div>
              <button onClick={() => setShowDdmGlobal(false)} aria-label="Fermer">
                <X size={22} color={COLORS.ardoise} />
              </button>
            </div>
            <ErrorBoundary>
              <DdmManager
                me={me}
                products={products}
                saveProducts={saveProducts}
                tasks={tasks}
                saveTasks={saveTasks}
                casse={casse}
                saveCasse={saveCasse}
              />
            </ErrorBoundary>
          </div>
        </div>
      )}

      {showLivraisonGlobal && (
        <LivraisonReception
          me={me}
          products={products}
          livraisons={livraisons}
          saveLivraisons={saveLivraisons}
          manques={manques}
          saveManques={saveManques}
          onClose={() => setShowLivraisonGlobal(false)}
        />
      )}

      {showCasseGlobal && (
        <CasseModal me={me} products={products} saveProducts={saveProducts} casse={casse} saveCasse={saveCasse} onClose={() => setShowCasseGlobal(false)} />
      )}

      {showQuickAddGlobal && (
        <QuickAddScreen
          me={me}
          products={products}
          saveProducts={saveProducts}
          tasks={tasks}
          saveTasks={saveTasks}
          onExit={() => setShowQuickAddGlobal(false)}
        />
      )}

      <nav
        style={{ background: "#FFFFFF", borderTop: "1px solid #EBEBEB" }}
        className="fixed bottom-0 inset-x-0 z-20 flex px-2 pt-1.5 pb-2 max-w-2xl lg:max-w-4xl xl:max-w-5xl mx-auto"
      >
        {[
          { id: "produits", label: "Produits", icon: Package },
          { id: "taches", label: "Tâches", icon: CheckSquare },
          { id: "annonces", label: "Annonces", icon: MessageSquare },
        ].map((t) => (
          <button
            key={t.id}
            onClick={() => setTab(t.id)}
            className="flex-1 flex flex-col items-center gap-0.5 py-1 relative"
            style={{ color: tab === t.id ? COLORS.vert : "#717171" }}
          >
            <span className="relative">
              <t.icon size={20} />
              {t.id === "taches" && nouvellesTachesCount > 0 && (
                <span
                  style={{ background: COLORS.tomate, borderColor: "#FFFFFF" }}
                  className="absolute -top-1 -right-1.5 w-2.5 h-2.5 rounded-full border-2"
                  aria-label={`${nouvellesTachesCount} nouvelle(s) tâche(s)`}
                />
              )}
            </span>
            <span className="text-[11px]" style={{ fontWeight: tab === t.id ? 600 : 500 }}>
              {t.label}
            </span>
          </button>
        ))}
      </nav>

      {showProfile && (
        <ProfileModal
          me={me}
          setMe={setMe}
          employees={employees}
          saveEmployees={saveEmployees}
          adminCode={adminCode}
          saveAdminCode={saveAdminCode}
          demandes={demandes}
          saveDemandes={saveDemandes}
          onClose={() => setShowProfile(false)}
          onLogout={() => {
            setShowProfile(false);
            handleSwitchUser();
          }}
        />
      )}
    </div>
  );
}

function GlobalErrorCatcher({ children }) {
  const [globalError, setGlobalError] = useState(null);

  useEffect(() => {
    const handleError = (event) => {
      setGlobalError({
        message: event.message || "Erreur inconnue",
        stack: event.error && event.error.stack ? event.error.stack : "",
      });
    };
    const handleRejection = (event) => {
      const reason = event.reason;
      setGlobalError({
        message: reason && reason.message ? reason.message : String(reason),
        stack: reason && reason.stack ? reason.stack : "",
      });
    };
    window.addEventListener("error", handleError);
    window.addEventListener("unhandledrejection", handleRejection);
    return () => {
      window.removeEventListener("error", handleError);
      window.removeEventListener("unhandledrejection", handleRejection);
    };
  }, []);

  if (globalError) {
    return (
      <div style={{ background: COLORS.creme, minHeight: "100vh" }} className="p-5 overflow-y-auto">
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.tomate }} className="text-base font-bold mb-3">
          Erreur technique — envoie cette capture à Allan
        </div>
        <div
          style={{ color: COLORS.ardoise, whiteSpace: "pre-wrap", fontFamily: "monospace", background: COLORS.card }}
          className="text-xs mb-4 p-3 rounded-lg border"
        >
          {globalError.message}
          {globalError.stack ? "\n\n" + globalError.stack : ""}
        </div>
        <button
          onClick={() => window.location.reload()}
          style={{ background: COLORS.vert }}
          className="text-white rounded-lg px-4 py-2.5 text-sm font-medium"
        >
          Recharger l'app
        </button>
      </div>
    );
  }

  return <ErrorBoundary>{children}</ErrorBoundary>;
}

export default function App() {
  return (
    <GlobalErrorCatcher>
      <AppInner />
    </GlobalErrorCatcher>
  );
}

const DARK_CSS = `html.dark-mode{filter:invert(1) hue-rotate(180deg);background:#fff;}
html.dark-mode img,html.dark-mode video,html.dark-mode canvas{filter:invert(1) hue-rotate(180deg);}`;

if (typeof document !== "undefined") {
  try {
    const st = document.createElement("style");
    st.id = "dark-css";
    st.textContent = DARK_CSS;
    document.head.appendChild(st);
    if (localStorage.getItem("darkMode") === "1") document.documentElement.classList.add("dark-mode");
  } catch (e) {}
}

function setDarkMode(on) {
  try {
    document.documentElement.classList.toggle("dark-mode", on);
    localStorage.setItem("darkMode", on ? "1" : "0");
  } catch (e) {}
}

const FONT_IMPORT = `@import url('https://fonts.googleapis.com/css2?family=Poppins:wght@500;600;700;800&family=Inter:wght@400;500;600;700&display=swap');`;

function estVisible(e) {
  return (e.name || "").trim().toLowerCase() !== "admin";
}

function generateAdminCode() {
  return Math.floor(100000 + Math.random() * 900000).toString();
}

function LegalModal({ onClose }) {
  const bloc = (titre, texte) => (
    <div className="mb-4">
      <div style={{ color: COLORS.vert, fontFamily: "'Poppins', sans-serif" }} className="text-sm font-semibold mb-1">
        {titre}
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs leading-relaxed opacity-80">
        {texte}
      </div>
    </div>
  );
  return (
    <div
      className="fixed inset-0 flex items-center justify-center p-4"
      style={{ background: "rgba(38,36,33,0.7)", zIndex: 90 }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440, maxHeight: "88vh" }}
        className="w-full shadow-2xl flex flex-col"
      >
        <div className="px-5 pt-5 pb-3 flex items-center justify-between">
          <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg font-bold">
            Mentions légales et conditions d'utilisation
          </div>
          <button onClick={onClose} aria-label="Fermer">
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>
        <div className="px-5 pb-5 overflow-y-auto">
          {bloc(
            "1. Nature de l'application",
            "MyÉpicerie est un outil interne d'organisation créé pour l'équipe épicerie de Grand Frais La Seyne-sur-Mer (planning, tâches, produits, réapprovisionnement, inventaires). Elle est à usage strictement professionnel et réservé aux membres de l'équipe. Ce n'est pas une application officielle de l'enseigne et elle ne remplace aucun outil ni aucune procédure de l'entreprise."
          )}
          {bloc(
            "2. Responsable de l'application",
            "L'application est administrée par le chef d'équipe épicerie, qui est la personne à contacter pour toute question, demande de modification ou demande concernant vos données."
          )}
          {bloc(
            "3. Données enregistrées",
            "Sont enregistrés : ton prénom, ton poste, ton rayon, un mot de passe (stocké sous forme chiffrée, jamais en clair), ton planning, tes demandes de congés et les tâches, inventaires et mouvements de produits que tu saisis. Aucun numéro de téléphone n'est collecté ni affiché. Les données de l'équipe sont partagées entre les membres de l'équipe, selon leur rôle."
          )}
          {bloc(
            "4. Hébergement et services tiers",
            "Les données sont stockées sur un service de base de données en ligne et l'application est hébergée sur un service d'hébergement web. Lors d'un scan de code-barres, le code peut être envoyé à la base publique Open Food Facts pour retrouver le nom du produit. Si tu actives les notifications, ton appareil est enregistré pour recevoir les alertes de l'équipe."
          )}
          {bloc(
            "5. Caméra",
            "La caméra sert uniquement à lire les codes-barres. Aucune image ni vidéo n'est enregistrée ni envoyée."
          )}
          {bloc(
            "6. Tes droits",
            "Tu peux demander à consulter, corriger ou faire supprimer tes données en t'adressant au chef d'équipe. Tes données ne sont ni vendues ni utilisées à d'autres fins que le fonctionnement de l'équipe."
          )}
          {bloc(
            "7. Règles d'utilisation",
            "Utilise l'application uniquement pour le travail, ne communique pas tes identifiants et ne saisis pas d'informations sensibles ou personnelles sur d'autres personnes. Les informations de l'application (DLC, DDM, quantités, alertes) sont des aides : en cas de doute, la référence reste les systèmes et consignes officiels du magasin. Tout usage abusif peut entraîner la suppression du compte."
          )}
          {bloc(
            "8. Responsabilité",
            "L'application est fournie telle quelle, sans garantie de disponibilité permanente ni d'absence d'erreur. Aucune responsabilité ne peut être retenue en cas de perte de données ou d'indisponibilité temporaire."
          )}
          <div style={{ color: COLORS.ardoise }} className="text-[11px] opacity-50 mt-2">
            Dernière mise à jour : octobre 2026. Ce texte est un modèle d'information interne et n'a pas valeur de conseil juridique.
          </div>
          <button
            onClick={onClose}
            style={{ background: COLORS.vert }}
            className="w-full text-white rounded-lg py-2.5 text-sm font-medium mt-4"
          >
            Fermer
          </button>
        </div>
      </div>
    </div>
  );
}

function ProfileModal({ me, setMe, employees, saveEmployees, onClose, onLogout, adminCode, saveAdminCode, demandes, saveDemandes }) {
  const [rayon, setRayon] = useState(me.rayon);
  const [role, setRole] = useState(me.role || "Employé");
  const [codeInput, setCodeInput] = useState("");
  const [showCodeConfirm, setShowCodeConfirm] = useState(false);
  const [oldPwd, setOldPwd] = useState("");
  const [newPwd, setNewPwd] = useState("");
  const [newPwd2, setNewPwd2] = useState("");
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const [saving, setSaving] = useState(false);
  const [codeRevealed, setCodeRevealed] = useState(false);
  const [showEquipe, setShowEquipe] = useState(false);
  const [showLegalProfil, setShowLegalProfil] = useState(false);
  const [demandeTexte, setDemandeTexte] = useState("");
  const [demandeEnvoi, setDemandeEnvoi] = useState(false);
  const [demandeNotice, setDemandeNotice] = useState("");

  const envoyerDemande = async () => {
    const texte = demandeTexte.trim();
    if (!texte || demandeEnvoi) return;
    setDemandeEnvoi(true);
    setDemandeNotice("");
    try {
      const nouvelle = {
        id: uid(),
        auteur: me.name,
        message: texte,
        createdAt: new Date().toISOString(),
        traitee: false,
      };
      await saveDemandes([nouvelle, ...(demandes || [])]);
      const chefs = employees.filter((e) => e.role === "Chef").map((e) => e.name);
      if (chefs.length > 0) {
        sendPushNotification({
          title: "💡 Demande de modification de l'app",
          body: `${me.name} : ${texte.slice(0, 120)}`,
          targetNames: chefs,
          url: "/",
        });
      }
      setDemandeTexte("");
      setDemandeNotice("Demande envoyée au chef ✓");
    } catch (e) {
      setDemandeNotice("Impossible d'envoyer, réessaie.");
    } finally {
      setDemandeEnvoi(false);
    }
  };

  const myRecord = employees.find((e) => e.name.toLowerCase() === me.name.toLowerCase());
  const [congeColor, setCongeColor] = useState(myRecord?.congeColor || defaultCongeColor(me.name));
  const [pushStatus, setPushStatus] = useState("inconnu");
  const [pushLoading, setPushLoading] = useState(false);

  useEffect(() => {
    (async () => {
      if (!("serviceWorker" in navigator) || !("PushManager" in window)) {
        setPushStatus("non-supporte");
        return;
      }
      try {
        const registration = await navigator.serviceWorker.ready;
        const subscription = await registration.pushManager.getSubscription();
        setPushStatus(subscription ? "actif" : "inactif");
      } catch (e) {
        setPushStatus("non-supporte");
      }
    })();
  }, []);

  const activerPush = async () => {
    setPushLoading(true);
    const result = await subscribeToPush(me.name);
    setPushLoading(false);
    if (result.ok) {
      setPushStatus("actif");
      setMessage("Notifications activées sur cet appareil.");
    } else {
      setError(result.reason || "Impossible d'activer les notifications.");
    }
  };

  const desactiverPush = async () => {
    setPushLoading(true);
    await unsubscribeFromPush();
    setPushLoading(false);
    setPushStatus("inactif");
    setMessage("Notifications désactivées sur cet appareil.");
  };

  const saveCongeColor = async (couleur) => {
    setCongeColor(couleur);
    const next = employees.map((e) => (e.id === myRecord?.id ? { ...e, congeColor: couleur } : e));
    await saveEmployees(next);
    setMessage("Couleur mise à jour.");
  };

  const saveRayon = async () => {
    setError("");
    setMessage("");
    if (rayon === me.rayon) return;
    const next = employees.map((e) => (e.id === myRecord?.id ? { ...e, rayon } : e));
    await saveEmployees(next);
    const updatedMe = { ...me, rayon };
    setMe(updatedMe);
    await storageSet("me", updatedMe, false);
    setMessage("Rayon mis à jour.");
  };

  const confirmRoleChange = async () => {
    setError("");
    setMessage("");
    if (!adminCode) {
      setError("Aucun code admin n'a encore été généré. Demande à un chef de le générer depuis son profil.");
      return;
    }
    if (codeInput.trim() !== adminCode) {
      setError("Code admin incorrect.");
      return;
    }
    const next = employees.map((e) => (e.id === myRecord?.id ? { ...e, role } : e));
    await saveEmployees(next);
    const updatedMe = { ...me, role };
    setMe(updatedMe);
    await storageSet("me", updatedMe, false);
    setMessage("Poste mis à jour.");
    setCodeInput("");
    setShowCodeConfirm(false);
  };

  const regenerateAdminCode = async () => {
    const code = generateAdminCode();
    await saveAdminCode(code);
    setCodeRevealed(true);
    setMessage("Nouveau code admin généré.");
  };

  const changePassword = async () => {
    setError("");
    setMessage("");
    if (!oldPwd || !newPwd || !newPwd2) {
      setError("Remplis les trois champs pour changer de mot de passe.");
      return;
    }
    if (newPwd !== newPwd2) {
      setError("Les nouveaux mots de passe ne correspondent pas.");
      return;
    }
    setSaving(true);
    const oldHash = await hashPassword(oldPwd);
    if (myRecord?.pwdHash && myRecord.pwdHash !== oldHash) {
      setSaving(false);
      setError("Mot de passe actuel incorrect.");
      return;
    }
    const newHash = await hashPassword(newPwd);
    const next = employees.map((e) => (e.id === myRecord?.id ? { ...e, pwdHash: newHash } : e));
    await saveEmployees(next);
    setSaving(false);
    setOldPwd("");
    setNewPwd("");
    setNewPwd2("");
    setMessage("Mot de passe changé.");
  };

  return (
    <div
      className="fixed inset-0 flex items-end sm:items-center justify-center z-20"
      style={{ background: "rgba(38,36,33,0.45)" }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, borderRadius: "20px 20px 0 0", maxWidth: 440 }}
        className="w-full sm:rounded-2xl p-6 max-h-[90vh] overflow-y-auto"
      >
        <div className="flex items-center justify-between mb-4">
          <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl">
            Mon profil
          </div>
          <button onClick={onClose}>
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Prénom
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-3">
            {me.name}
          </div>

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Rayon
          </div>
          <div className="flex gap-2">
            <select
              value={rayon}
              onChange={(e) => setRayon(e.target.value)}
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm"
            >
              {RAYONS.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
            {rayon !== me.rayon && (
              <button onClick={saveRayon} style={{ background: COLORS.vert }} className="text-white rounded-lg px-3 text-sm">
                OK
              </button>
            )}
          </div>

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1 mt-3">
            Poste
          </div>
          <div className="flex gap-2">
            <select
              value={role}
              onChange={(e) => {
                setRole(e.target.value);
                setError("");
                setMessage("");
                setShowCodeConfirm(e.target.value !== (me.role || "Employé"));
              }}
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm"
            >
              {ROLES.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
          </div>

          {showCodeConfirm && (
            <div className="flex gap-2 mt-2">
              <input
                value={codeInput}
                onChange={(e) => setCodeInput(e.target.value)}
                placeholder="Code admin à 6 chiffres"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
              />
              <button onClick={confirmRoleChange} style={{ background: COLORS.vert }} className="text-white rounded-lg px-3 text-sm">
                Confirmer
              </button>
            </div>
          )}

        </div>

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1 flex items-center gap-2">
            <Bell size={15} color={COLORS.vert} /> Notifications
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
            Reçois une alerte même quand l'app est fermée (annonces importantes, tâches qui te sont assignées).
          </div>
          {pushStatus === "non-supporte" && (
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
              Non disponible sur ce navigateur/appareil.
            </div>
          )}
          {pushStatus === "actif" && (
            <button
              onClick={desactiverPush}
              disabled={pushLoading}
              style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
              className="w-full border-2 rounded-lg py-2 text-sm font-medium disabled:opacity-60"
            >
              {pushLoading ? "…" : "Désactiver sur cet appareil"}
            </button>
          )}
          {(pushStatus === "inactif" || pushStatus === "inconnu") && (
            <button
              onClick={activerPush}
              disabled={pushLoading}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-lg py-2 text-sm font-medium disabled:opacity-60"
            >
              {pushLoading ? "…" : "Activer sur cet appareil"}
            </button>
          )}
        </div>

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
            Ma couleur pour le calendrier des congés
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
            Sert à te distinguer des autres sur le calendrier de l'onglet Congés.
          </div>
          <div className="flex flex-wrap gap-2">
            {CONGE_COLOR_PALETTE.map((c) => (
              <button
                key={c.valeur}
                onClick={() => saveCongeColor(c.valeur)}
                aria-label={c.nom}
                style={{
                  background: c.valeur,
                  outline: congeColor === c.valeur ? `2px solid ${COLORS.ardoise}` : "none",
                  outlineOffset: 2,
                }}
                className="w-8 h-8 rounded-full flex items-center justify-center shrink-0"
              >
                {congeColor === c.valeur && <Check size={14} color="#fff" />}
              </button>
            ))}
          </div>
        </div>

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium flex items-center gap-2 mb-2">
            <MessageSquare size={15} color={COLORS.vert} /> Demander une modification de l'app
          </div>
          <textarea
            value={demandeTexte}
            onChange={(e) => setDemandeTexte(e.target.value)}
            rows={3}
            placeholder="Décris ce que tu aimerais changer ou ajouter…"
            style={{ borderColor: `${COLORS.vert}33`, background: COLORS.creme }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
          />
          <button
            onClick={envoyerDemande}
            disabled={!demandeTexte.trim() || demandeEnvoi}
            style={{ background: COLORS.vert, opacity: !demandeTexte.trim() || demandeEnvoi ? 0.5 : 1 }}
            className="w-full text-white rounded-lg py-2 text-sm font-medium"
          >
            {demandeEnvoi ? "Envoi…" : "Envoyer au chef"}
          </button>
          {demandeNotice && (
            <div style={{ color: COLORS.vert }} className="text-xs mt-2">
              {demandeNotice}
            </div>
          )}
        </div>

        <button
          onClick={() => setShowLegalProfil(true)}
          style={{ background: COLORS.card, color: COLORS.ardoise }}
          className="w-full rounded-xl p-4 mb-4 shadow-sm text-sm font-medium flex items-center gap-2"
        >
          <FileText size={15} color={COLORS.vert} /> Mentions légales et conditions d'utilisation
        </button>
        {showLegalProfil && <LegalModal onClose={() => setShowLegalProfil(false)} />}

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <button onClick={() => setShowEquipe(!showEquipe)} className="w-full flex items-center justify-between">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium flex items-center gap-2">
              <Users size={15} color={COLORS.vert} /> Équipe ({employees.filter(estVisible).length})
            </div>
            <ChevronLeft size={16} color={COLORS.vert} style={{ transform: showEquipe ? "rotate(90deg)" : "rotate(-90deg)" }} />
          </button>
          {showEquipe && (
            <div className="mt-3">
              <EquipeTab employees={employees} />
            </div>
          )}
        </div>

        {me.role === "Chef" && (
          <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
              Code admin
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              Ce code est demandé à tout le monde (y compris toi) pour changer de poste. Ne le partage qu'avec qui de droit.
            </div>
            {adminCode ? (
              <div className="flex items-center gap-2 mb-3">
                <div
                  style={{ background: `${COLORS.vert}18`, color: COLORS.vert, letterSpacing: 3 }}
                  className="flex-1 rounded-lg px-3 py-2 text-sm font-mono font-semibold text-center"
                >
                  {codeRevealed ? adminCode : "••••••"}
                </div>
                <button
                  onClick={() => setCodeRevealed(!codeRevealed)}
                  style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                  className="border rounded-lg px-3 py-2 text-xs font-medium"
                >
                  {codeRevealed ? "Cacher" : "Voir"}
                </button>
              </div>
            ) : (
              <div style={{ color: COLORS.tomate }} className="text-xs mb-3">
                Aucun code généré pour l'instant.
              </div>
            )}
            <button
              onClick={regenerateAdminCode}
              style={{ background: COLORS.moutarde }}
              className="w-full text-white rounded-lg py-2 text-sm font-medium"
            >
              {adminCode ? "Générer un nouveau code" : "Générer le code admin"}
            </button>
          </div>
        )}

        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-3">
            Changer de mot de passe
          </div>
          <input
            type="password"
            value={oldPwd}
            onChange={(e) => setOldPwd(e.target.value)}
            placeholder="Mot de passe actuel"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />
          <input
            type="password"
            value={newPwd}
            onChange={(e) => setNewPwd(e.target.value)}
            placeholder="Nouveau mot de passe"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />
          <input
            type="password"
            value={newPwd2}
            onChange={(e) => setNewPwd2(e.target.value)}
            placeholder="Confirme le nouveau mot de passe"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
          />
          <button
            onClick={changePassword}
            disabled={saving}
            style={{ background: COLORS.vert }}
            className="w-full text-white rounded-lg py-2 text-sm font-medium disabled:opacity-60"
          >
            {saving ? "…" : "Mettre à jour le mot de passe"}
          </button>
        </div>

        {error && (
          <div style={{ color: COLORS.tomate }} className="text-xs mb-3 flex items-center gap-1">
            <AlertTriangle size={12} /> {error}
          </div>
        )}
        {message && (
          <div style={{ color: COLORS.vert }} className="text-xs mb-3">
            {message}
          </div>
        )}

        <button
          onClick={onLogout}
          style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
          className="w-full border-2 rounded-lg py-2 text-sm font-medium"
        >
          Se déconnecter
        </button>
      </div>
    </div>
  );
}

function ReapproReserveScreen({ me, reappro, saveReappro, products, reapproHistory, saveReapproHistory, manques, saveManques, onExit }) {
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [manualCode, setManualCode] = useState("");
  const [flashNotice, setFlashNotice] = useState("");
  const [flashType, setFlashType] = useState("ok");
  const [picked, setPicked] = useState([]);
  const [manquants, setManquants] = useState([]);
  const reapproRef = useRef(reappro);
  const [alertProduct, setAlertProduct] = useState(null);

  useEffect(() => {
    reapproRef.current = reappro;
  }, [reappro]);

  const handleCode = useCallback(
    async (code) => {
      if (pausedRef.current) return;
      pausedRef.current = true;
      const trimmed = code.trim();
      const currentReappro = reapproRef.current;
      const produitTrouve = products.find((p) => p.reference && p.reference.trim() === trimmed);

      let match = currentReappro.find((r) => !r.checked && r.reference && r.reference.trim() === trimmed);
      if (!match && produitTrouve) {
        match = currentReappro.find((r) => !r.checked && r.label === produitTrouve.nom);
      }

      if (match) {
        const next = currentReappro.map((r) => (r.id === match.id ? { ...r, checked: true } : r));
        await saveReappro(next);
        setPicked((p) => [...p, { label: match.label, rayon: match.rayon, quantite: match.quantite, unite: match.unite }]);
        setFlashType("ok");
        setFlashNotice(`✓ ${match.label} coché`);
      } else {
        setFlashType("error");
        setFlashNotice("Cet article n'est pas dans la liste de réappro.");
      }

      const aUneAlerte = produitTrouve && produitAAlerte(produitTrouve);
      if (aUneAlerte) {
        setAlertProduct(produitTrouve);
        setTimeout(() => setFlashNotice(""), 1400);
      } else {
        setTimeout(() => {
          setFlashNotice("");
          pausedRef.current = false;
        }, 1400);
      }
    },
    [products, saveReappro]
  );

  const fermerAlerte = () => {
    setAlertProduct(null);
    pausedRef.current = false;
  };

  useEffect(() => {
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current, (result) => {
          if (cancelled || pausedRef.current) return;
          if (result) handleCode(result.getText());
        });
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }

    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode]);

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
    setManualCode("");
  };

  const signalerManquant = async (item) => {
    const next = reappro.map((r) => (r.id === item.id ? { ...r, manquant: true } : r));
    await saveReappro(next);
    setManquants((m) => [...m, { label: item.label, rayon: item.rayon, quantite: item.quantite, unite: item.unite }]);
    const entreeManque = {
      id: uid(),
      label: item.label,
      rayon: item.rayon,
      quantite: item.quantite,
      unite: item.unite,
      reportedBy: me.name,
      createdAt: new Date().toISOString(),
      resolved: false,
    };
    await saveManques([entreeManque, ...manques]);
  };

  const restants = reappro.filter((r) => !r.checked);
  const listeAffichee = [...reappro].sort((a, b) => {
    if (a.checked !== b.checked) return a.checked ? 1 : -1;
    return new Date(b.createdAt) - new Date(a.createdAt);
  });

  const terminerSeance = async () => {
    if (picked.length > 0 || manquants.length > 0) {
      const session = {
        id: uid(),
        date: todayKey(),
        items: picked,
        manquants,
        startedBy: me.name,
        createdAt: new Date().toISOString(),
      };
      await saveReapproHistory([session, ...reapproHistory]);
    }
    onExit();
  };

  return (
    <div className="fixed inset-0 z-50 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vertClair }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            Réappro — Réserve
          </div>
          <div className="text-xs opacity-90">
            {picked.length} coché{picked.length > 1 ? "s" : ""} · {manquants.length} manquant{manquants.length > 1 ? "s" : ""} · {restants.length}{" "}
            restant{restants.length > 1 ? "s" : ""}
          </div>
        </div>
        <button onClick={terminerSeance} className="text-white text-sm font-medium">
          Terminer
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        {cameraSupported ? (
          <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
            <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
            <div
              className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
              style={{ borderColor: COLORS.moutarde, height: 70 }}
            />
            {flashNotice && (
              <div
                style={{ background: flashType === "ok" ? "rgba(0,150,100,0.85)" : "rgba(150,20,20,0.85)" }}
                className="absolute inset-x-0 bottom-0 text-white text-sm text-center py-2"
              >
                {flashNotice}
              </div>
            )}
          </div>
        ) : (
          <div
            style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
            className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2"
          >
            <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
            <div>{cameraError || "Le scan caméra n'est pas disponible sur ce navigateur/appareil."}</div>
          </div>
        )}

        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
          Ou saisis le code manuellement
        </div>
        <div className="flex gap-2 mb-5">
          <input
            value={manualCode}
            onChange={(e) => setManualCode(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
            placeholder="Ex: 3245678901234"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
          />
          <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
            OK
          </button>
        </div>

        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Liste ({restants.length} restant{restants.length > 1 ? "s" : ""})
        </div>
        {listeAffichee.length === 0 ? (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
            Rien dans la liste de réappro.
          </div>
        ) : (
          listeAffichee.map((item) => (
            <div key={item.id} style={{ background: COLORS.card }} className="rounded-lg p-3 mb-2 flex items-center justify-between gap-2">
              <div className="flex items-center gap-2 min-w-0">
                {item.checked && <Check size={14} color={COLORS.vertClair} className="shrink-0" />}
                <div className="min-w-0">
                  <div
                    style={{ color: COLORS.ardoise, textDecoration: item.checked ? "line-through" : "none", opacity: item.checked ? 0.5 : 1 }}
                    className="text-sm truncate"
                  >
                    {item.label}
                  </div>
                  <div style={{ color: item.manquant ? COLORS.tomate : COLORS.ardoise, opacity: item.checked ? 0.4 : item.manquant ? 1 : 0.5 }} className="text-xs">
                    {item.manquant
                      ? "Signalé manquant en réserve"
                      : `${item.quantite || 1} ${item.unite || "Pack"}${(item.quantite || 1) > 1 ? "s" : ""} · ${item.rayon}`}
                  </div>
                </div>
              </div>
              {!item.checked && !item.manquant && (
                <button
                  onClick={() => signalerManquant(item)}
                  style={{ color: COLORS.tomate }}
                  className="text-xs font-medium shrink-0"
                >
                  Manquant
                </button>
              )}
            </div>
          ))
        )}
      </div>

      {alertProduct && <ProductAlertPopup product={alertProduct} onClose={fermerAlerte} />}
    </div>
  );
}

function ReapproScanAjoutScreen({ me, reappro, saveReappro, products, onExit }) {
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const [sessionRayon, setSessionRayon] = useState(null);
  const [rayonChoisi, setRayonChoisi] = useState(RAYONS[0]);
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [manualCode, setManualCode] = useState("");
  const [draft, setDraft] = useState(null); // { nom, reference, unite, quantite }
  const [sessionCount, setSessionCount] = useState(0);
  const [alertProduct, setAlertProduct] = useState(null);

  const handleCode = useCallback(
    (code) => {
      if (pausedRef.current) return;
      pausedRef.current = true;
      const trimmed = code.trim();
      const produit = products.find((p) => p.reference && p.reference.trim() === trimmed);
      if (produit) {
        setDraft({ nom: produit.nom, reference: produit.reference, unite: "Pack", quantite: "1" });
        if (produitAAlerte(produit)) {
          setAlertProduct(produit);
        }
      } else {
        setDraft({ nom: "", reference: trimmed, unite: "Pack", quantite: "1" });
      }
    },
    [products]
  );

  useEffect(() => {
    if (!sessionRayon) return;
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current, (result) => {
          if (cancelled || pausedRef.current) return;
          if (result) handleCode(result.getText());
        });
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }

    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode, sessionRayon]);

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
    setManualCode("");
  };

  const annulerDraft = () => {
    setDraft(null);
    pausedRef.current = false;
  };

  const confirmerAjout = async () => {
    if (!draft || !draft.nom.trim()) return;
    const item = {
      id: uid(),
      label: draft.nom.trim(),
      unite: draft.unite,
      quantite: parseInt(draft.quantite, 10) || 1,
      rayon: sessionRayon,
      reference: draft.reference || null,
      checked: false,
      addedBy: me.name,
      createdAt: new Date().toISOString(),
    };
    await saveReappro([item, ...reappro]);
    setSessionCount((c) => c + 1);
    setDraft(null);
    pausedRef.current = false;
  };

  if (!sessionRayon) {
    return (
      <div className="fixed inset-0 z-50 flex flex-col" style={{ background: COLORS.creme }}>
        <style>{FONT_IMPORT}</style>
        <div style={{ background: COLORS.vertClair }} className="px-4 pt-4 pb-3 flex items-center justify-between">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold text-white">
            Réappro — Scan en rayon
          </div>
          <button onClick={onExit} className="text-white">
            <X size={22} />
          </button>
        </div>
        <div className="flex-1 flex flex-col items-center justify-center p-6">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1 text-center">
            Pour quel rayon scannes-tu des articles ?
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4 text-center">
            Tous les articles ajoutés durant cette séance seront affectés à ce rayon.
          </div>
          <select
            value={rayonChoisi}
            onChange={(e) => setRayonChoisi(e.target.value)}
            style={{ borderColor: `${COLORS.vert}33`, maxWidth: 320 }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
          >
            {RAYONS.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>
          <button
            onClick={() => setSessionRayon(rayonChoisi)}
            style={{ background: COLORS.vertClair, maxWidth: 320 }}
            className="w-full text-white rounded-lg py-2.5 text-sm font-medium"
          >
            Commencer le scan
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="fixed inset-0 z-50 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vertClair }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            Réappro — Scan en rayon
          </div>
          <div className="text-xs opacity-90">
            Rayon : {sessionRayon} · {sessionCount} article{sessionCount > 1 ? "s" : ""} ajouté{sessionCount > 1 ? "s" : ""}
          </div>
        </div>
        <button onClick={onExit} className="text-white">
          <X size={22} />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        <div style={{ display: draft ? "none" : "block" }}>
          {cameraSupported ? (
            <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
              <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
              <div
                className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
                style={{ borderColor: COLORS.moutarde, height: 70 }}
              />
            </div>
          ) : (
            <div
              style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
              className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2"
            >
              <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
              <div>{cameraError || "Le scan caméra n'est pas disponible sur ce navigateur/appareil."}</div>
            </div>
          )}

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Ou saisis le code manuellement
          </div>
          <div className="flex gap-2">
            <input
              value={manualCode}
              onChange={(e) => setManualCode(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
              placeholder="Ex: 3245678901234"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
              OK
            </button>
          </div>
        </div>

        {draft && (
          <div style={{ background: COLORS.card }} className="rounded-2xl p-4 shadow-sm">
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              Code scanné : {draft.reference}
            </div>

            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Nom de l'article
            </div>
            <input
              value={draft.nom}
              onChange={(e) => setDraft({ ...draft, nom: e.target.value })}
              placeholder="Nom de l'article…"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
              autoFocus
            />

            <div className="flex gap-2 mb-4">
              <select
                value={draft.unite}
                onChange={(e) => setDraft({ ...draft, unite: e.target.value })}
                className="flex-1 border rounded-lg px-3 py-2 text-sm"
              >
                <option value="Pack">Pack</option>
                <option value="Bouteille">Bouteille</option>
              </select>
              <input
                type="number"
                min="1"
                value={draft.quantite}
                onChange={(e) => setDraft({ ...draft, quantite: e.target.value })}
                placeholder="Nombre"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-24 border rounded-lg px-3 py-2 text-sm outline-none"
              />
            </div>

            <div className="flex gap-2">
              <button
                onClick={annulerDraft}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }}
                className="flex-1 border rounded-lg py-2 text-sm font-medium"
              >
                Annuler
              </button>
              <button
                onClick={confirmerAjout}
                disabled={!draft.nom.trim()}
                style={{ background: COLORS.vertClair, opacity: !draft.nom.trim() ? 0.5 : 1 }}
                className="flex-1 text-white rounded-lg py-2 text-sm font-medium"
              >
                Ajouter et scanner suivant
              </button>
            </div>
          </div>
        )}
      </div>

      {alertProduct && <ProductAlertPopup product={alertProduct} onClose={() => setAlertProduct(null)} />}
    </div>
  );
}

function ReapproModal({ me, reappro, saveReappro, products, reapproHistory, saveReapproHistory, manques, saveManques, onClose }) {
  const [draftNom, setDraftNom] = useState("");
  const [draftUnite, setDraftUnite] = useState("Pack");
  const [draftQuantite, setDraftQuantite] = useState("1");
  const [draftRayon, setDraftRayon] = useState(RAYONS[0]);
  const [draftReference, setDraftReference] = useState(null);
  const [showScanReappro, setShowScanReappro] = useState(false);
  const [scanReapproNotice, setScanReapproNotice] = useState("");
  const [confirmingClearAll, setConfirmingClearAll] = useState(false);
  const [showReserve, setShowReserve] = useState(false);
  const [showScanContinu, setShowScanContinu] = useState(false);

  const resetDraft = () => {
    setDraftNom("");
    setDraftUnite("Pack");
    setDraftQuantite("1");
    setDraftRayon(RAYONS[0]);
    setDraftReference(null);
  };

  const addItem = async () => {
    const finalLabel = draftNom.trim();
    if (!finalLabel) return;
    const item = {
      id: uid(),
      label: finalLabel,
      unite: draftUnite,
      quantite: parseInt(draftQuantite, 10) || 1,
      rayon: draftRayon,
      reference: draftReference,
      checked: false,
      addedBy: me.name,
      createdAt: new Date().toISOString(),
    };
    await saveReappro([item, ...reappro]);
    resetDraft();
  };

  const handleScanReapproDetected = (code) => {
    setShowScanReappro(false);
    const trimmed = code.trim();
    const match = products.find((p) => p.reference && p.reference.trim() === trimmed);
    if (match) {
      setDraftNom(match.nom);
      setDraftRayon(getProductRayons(match)[0] || RAYONS[0]);
      setDraftReference(match.reference);
      setScanReapproNotice(`« ${match.nom} » trouvé — précise l'unité, la quantité et le rayon, puis Ajouter.`);
    } else {
      setDraftNom(trimmed);
      setDraftReference(trimmed);
      setScanReapproNotice("Aucun produit trouvé pour ce code — complète les infos manuellement.");
    }
    setTimeout(() => setScanReapproNotice(""), 4000);
  };

  const toggleItem = async (id) => {
    await saveReappro(reappro.map((r) => (r.id === id ? { ...r, checked: !r.checked } : r)));
  };

  const removeItem = async (id) => {
    await saveReappro(reappro.filter((r) => r.id !== id));
  };

  const viderListe = async () => {
    await saveReappro([]);
    setConfirmingClearAll(false);
  };

  const sorted = [...reappro].sort((a, b) => {
    if (a.checked !== b.checked) return a.checked ? 1 : -1;
    return new Date(b.createdAt) - new Date(a.createdAt);
  });

  return (
    <div
      className="fixed inset-0 flex items-center justify-center z-50 p-4"
      style={{ background: "rgba(38,36,33,0.55)" }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440 }}
        className="w-full p-6 max-h-[85vh] overflow-y-auto shadow-2xl flex flex-col"
      >
        <div className="flex items-start justify-between mb-1">
          <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-xl flex items-center gap-2">
            <ShoppingBasket size={20} /> Réapprovisionnement
          </div>
          <button onClick={onClose}>
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
          Choses à prendre en réserve pour remplir un rayon — indépendant des tâches.
        </div>

        <button
          onClick={() => setShowScanContinu(true)}
          style={{ background: COLORS.vertClair }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium flex items-center justify-center gap-2 mb-3"
        >
          <ScanLine size={16} /> Scanner plusieurs articles à la suite
        </button>

        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40 mb-2 text-center">
          — ou ajoute un article manuellement —
        </div>

        <div className="flex gap-2 mb-2">
          <input
            value={draftNom}
            onChange={(e) => setDraftNom(e.target.value)}
            placeholder="Ex: Huile d'olive…"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
          />
          <button
            type="button"
            onClick={() => setShowScanReappro(true)}
            style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
            className="border rounded-lg px-3 shrink-0"
            aria-label="Scanner un seul produit"
          >
            <ScanLine size={16} />
          </button>
        </div>

        {scanReapproNotice && (
          <div style={{ color: COLORS.vertClair }} className="text-xs mb-2">
            {scanReapproNotice}
          </div>
        )}

        {showScanReappro && (
          <ScanModal onDetected={handleScanReapproDetected} onClose={() => setShowScanReappro(false)} />
        )}

        {showScanContinu && (
          <ReapproScanAjoutScreen
            me={me}
            reappro={reappro}
            saveReappro={saveReappro}
            products={products}
            onExit={() => setShowScanContinu(false)}
          />
        )}

        <div className="flex gap-2 mb-2">
          <select
            value={draftUnite}
            onChange={(e) => setDraftUnite(e.target.value)}
            className="flex-1 border rounded-lg px-3 py-2 text-sm"
          >
            <option value="Pack">Pack</option>
            <option value="Bouteille">Bouteille</option>
          </select>
          <input
            type="number"
            min="1"
            value={draftQuantite}
            onChange={(e) => setDraftQuantite(e.target.value)}
            placeholder="Nombre"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-24 border rounded-lg px-3 py-2 text-sm outline-none"
          />
        </div>

        <div className="flex gap-2 mb-4">
          <select
            value={draftRayon}
            onChange={(e) => setDraftRayon(e.target.value)}
            className="flex-1 border rounded-lg px-3 py-2 text-sm"
          >
            {RAYONS.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>
          <button onClick={addItem} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
            Ajouter
          </button>
        </div>

        {sorted.filter((i) => !i.checked).length > 0 && (
          <button
            onClick={() => setShowReserve(true)}
            style={{ background: COLORS.vertClair }}
            className="w-full text-white rounded-lg py-2.5 text-sm font-medium flex items-center justify-center gap-2 mb-4"
          >
            <ScanLine size={16} /> Je suis en réserve — scanner pour retirer de la liste
          </button>
        )}

        {sorted.length > 0 && (
          <div className="flex justify-end mb-2">
            {!confirmingClearAll ? (
              <button
                onClick={() => setConfirmingClearAll(true)}
                style={{ color: COLORS.tomate }}
                className="text-xs font-medium flex items-center gap-1"
              >
                <Trash2 size={12} /> Tout supprimer
              </button>
            ) : (
              <div className="flex items-center gap-2">
                <span style={{ color: COLORS.ardoise }} className="text-xs opacity-70">
                  Supprimer toute la liste ?
                </span>
                <button onClick={viderListe} style={{ background: COLORS.tomate }} className="text-white rounded-lg px-2.5 py-1 text-xs font-medium">
                  Confirmer
                </button>
                <button onClick={() => setConfirmingClearAll(false)} style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                  Annuler
                </button>
              </div>
            )}
          </div>
        )}

        {sorted.length === 0 && (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
            Rien à prendre pour l'instant.
          </div>
        )}

        {sorted.map((item) => (
          <div key={item.id} className="flex items-center gap-3 py-1.5">
            <button
              onClick={() => toggleItem(item.id)}
              style={{
                background: item.checked ? COLORS.vert : "transparent",
                borderColor: COLORS.vert,
              }}
              className="w-6 h-6 rounded-md border-2 flex items-center justify-center shrink-0"
            >
              {item.checked && <Check size={14} color="white" />}
            </button>
            <div className="flex-1 min-w-0">
              <div
                style={{ color: COLORS.ardoise, textDecoration: item.checked ? "line-through" : "none" }}
                className="text-sm truncate"
              >
                {item.label}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
                {item.quantite || 1} {item.unite || "Pack"}
                {(item.quantite || 1) > 1 ? "s" : ""} · {item.rayon}
              </div>
            </div>
            <button onClick={() => removeItem(item.id)} className="opacity-30 hover:opacity-100 shrink-0">
              <Trash2 size={14} color={COLORS.tomate} />
            </button>
          </div>
        ))}
      </div>

      {showReserve && (
        <ReapproReserveScreen
          me={me}
          reappro={reappro}
          saveReappro={saveReappro}
          products={products}
          reapproHistory={reapproHistory}
          saveReapproHistory={saveReapproHistory}
          manques={manques}
          saveManques={saveManques}
          onExit={() => setShowReserve(false)}
        />
      )}
    </div>
  );
}

function RayonDetailScreen({ rayon, products, promos, tasks, taskStatuses, setTab, onClose }) {
  const today = todayKey();
  const jourAujourdhui = todayJour();

  const produitsRayon = products.filter((p) => getProductRayons(p).includes(rayon));

  const promosRayon = promos
    .map((p) => ({ ...p, status: promoStatus(p, today) }))
    .filter((p) => p.status !== "Terminée")
    .filter((p) => {
      const nomsPromo = p.produits && p.produits.length > 0 ? p.produits : p.produit ? [p.produit] : [];
      return nomsPromo.some((nom) => produitsRayon.some((prod) => prod.nom === nom));
    });

  const tachesRayon = tasks
    .filter((t) => t.rayon === rayon && isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }))
    .sort((a, b) => (a.status.done === b.status.done ? 0 : a.status.done ? 1 : -1));

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold text-white">
          {rayon}
        </div>
        <button onClick={onClose} className="text-white">
          <X size={22} />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Tâches à faire aujourd'hui
        </div>
        {tachesRayon.length === 0 ? (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-2">
            Aucune tâche prévue aujourd'hui.
          </div>
        ) : (
          tachesRayon.map((t) => (
            <Etiquette key={t.id} accent={t.status.done ? COLORS.vertClair : COLORS.moutarde} className="mb-2 p-3">
              <div className="flex items-center justify-between">
                <span
                  style={{ color: COLORS.ardoise, textDecoration: t.status.done ? "line-through" : "none" }}
                  className="text-sm"
                >
                  {t.label}
                </span>
                <span
                  style={{ color: t.status.done ? COLORS.vertClair : COLORS.moutarde }}
                  className="text-xs font-medium shrink-0 ml-2"
                >
                  {t.status.done ? "Fait" : "À faire"}
                </span>
              </div>
            </Etiquette>
          ))
        )}
        <button onClick={() => setTab("taches")} style={{ color: COLORS.vert }} className="text-xs font-medium mb-5">
          Voir dans Tâches →
        </button>

        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Promos en cours
        </div>
        {promosRayon.length === 0 ? (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-2">
            Aucune promo pour ce rayon actuellement.
          </div>
        ) : (
          promosRayon.map((p) => (
            <Etiquette key={p.id} accent={COLORS.moutarde} className="mb-2 p-3">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                {p.nom}
              </div>
              {p.reduction && (
                <div style={{ color: COLORS.moutarde }} className="text-xs font-medium">
                  {p.reduction}
                </div>
              )}
            </Etiquette>
          ))
        )}
        <button onClick={() => setTab("promos")} style={{ color: COLORS.vert }} className="text-xs font-medium mb-5">
          Voir dans Promos →
        </button>

        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Produits du rayon ({produitsRayon.length})
        </div>
        {produitsRayon.length === 0 ? (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-2">
            Aucun produit enregistré pour ce rayon.
          </div>
        ) : (
          produitsRayon.map((p) => (
            <Etiquette key={p.id} accent={COLORS.vert} className="mb-2 p-3">
              <div className="flex items-center justify-between">
                <span style={{ color: COLORS.ardoise }} className="text-sm">
                  {p.nom}
                </span>
              </div>
            </Etiquette>
          ))
        )}
        <button onClick={() => setTab("produits")} style={{ color: COLORS.vert }} className="text-xs font-medium">
          Voir dans Produits →
        </button>
      </div>
    </div>
  );
}

function PlanMagasinTab({ tasks, taskStatuses, setTab, products, promos, planGrid }) {
  const [rayonOuvert, setRayonOuvert] = useState(null);
  const [vueEnsemble, setVueEnsemble] = useState(true);
  const today = todayKey();
  const jourAujourdhui = todayJour();

  const tachesDuJour = tasks.filter((t) => isTaskActiveToday(t, today, jourAujourdhui));

  const calcStatut = (rayon) => {
    if (!rayon) return { rayon: null, faites: 0, total: 0, statut: "vide" };
    const tachesRayon = tachesDuJour.map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) })).filter((t) => t.rayon === rayon);
    const faites = tachesRayon.filter((t) => t.status.done).length;
    const enCours = tachesRayon.filter((t) => !t.status.done && t.status.claimedBy).length;
    const total = tachesRayon.length;
    let statut = "neutre";
    if (total > 0) {
      if (faites === total) statut = "fait";
      else if (faites === 0 && enCours === 0) statut = "rien";
      else statut = "partiel";
    }
    return { rayon, faites, total, statut };
  };

  const grille = planGrid || defaultPlanGrid();
  const cellules = [];
  for (let r = 0; r < grille.rows; r++) {
    for (let c = 0; c < grille.cols; c++) {
      const rayon = grille.cells[`${r}-${c}`] || null;
      cellules.push({ key: `${r}-${c}`, ...calcStatut(rayon) });
    }
  }

  const COULEURS_STATUT = {
    fait: { bg: PLAN_STATUS_COLORS.fait, text: "#fff" },
    partiel: { bg: PLAN_STATUS_COLORS.partiel, text: "#fff" },
    rien: { bg: PLAN_STATUS_COLORS.rien, text: "#fff" },
    neutre: { bg: "#E5E1D8", text: COLORS.ardoise },
    vide: { bg: "transparent", text: COLORS.ardoise },
  };

  return (
    <div>
      <div className="flex items-start justify-between gap-2 mb-1">
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold flex items-center gap-2">
          <MapPin size={18} color={COLORS.vert} /> Plan du magasin
        </div>
        <button
          onClick={() => setVueEnsemble(!vueEnsemble)}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="border rounded-full px-3 py-1 text-xs font-medium shrink-0 flex items-center gap-1"
        >
          {vueEnsemble ? <ChevronRight size={12} style={{ transform: "rotate(-45deg)" }} /> : <ChevronLeft size={12} style={{ transform: "rotate(-45deg)" }} />}
          {vueEnsemble ? "Vue détaillée" : "Vue d'ensemble"}
        </button>
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        {vueEnsemble
          ? "Vue d'ensemble — juste les couleurs, sans les noms. Touche une case pour voir de quel rayon il s'agit."
          : "Vue simplifiée par rayon — couleur selon l'avancement des tâches du jour. Touche un rayon pour voir ses produits, promos et tâches."}
      </div>

      <div className="flex flex-wrap gap-3 mb-5 text-xs">
        {[
          { statut: "fait", label: "Fait" },
          { statut: "partiel", label: "En cours" },
          { statut: "rien", label: "Rien de fait" },
          { statut: "neutre", label: "Pas de tâche aujourd'hui" },
        ].map((l) => (
          <div key={l.statut} className="flex items-center gap-1.5">
            <span style={{ background: COULEURS_STATUT[l.statut].bg }} className="w-3 h-3 rounded-full shrink-0" />
            <span style={{ color: COLORS.ardoise }} className="opacity-70">
              {l.label}
            </span>
          </div>
        ))}
      </div>

      {!vueEnsemble && grille.cols > 6 && (
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mb-2">
          Fais défiler horizontalement pour voir tous les rayons →
        </div>
      )}

      {vueEnsemble ? (
        <div
          className="grid gap-1"
          style={{ gridTemplateColumns: `repeat(${grille.cols}, minmax(0, 1fr))` }}
        >
          {cellules.map(({ key, rayon, statut }) =>
            rayon ? (
              <button
                key={key}
                onClick={() => setRayonOuvert(rayon)}
                aria-label={rayon}
                style={{ background: COULEURS_STATUT[statut].bg }}
                className="rounded-md aspect-square"
              />
            ) : (
              <div key={key} className="aspect-square" />
            )
          )}
        </div>
      ) : (
        <div className="overflow-x-auto -mx-1 px-1">
          <div
            className="grid gap-2"
            style={{ gridTemplateColumns: `repeat(${grille.cols}, minmax(84px, 1fr))`, width: grille.cols > 6 ? grille.cols * 88 : "100%" }}
          >
            {cellules.map(({ key, rayon, faites, total, statut }) =>
              rayon ? (
                <button
                  key={key}
                  onClick={() => setRayonOuvert(rayon)}
                  style={{ background: COULEURS_STATUT[statut].bg, color: COULEURS_STATUT[statut].text }}
                  className="rounded-xl p-3 flex flex-col items-center justify-center text-center aspect-square"
                >
                  <span className="text-xs font-semibold leading-tight">{rayon}</span>
                  {total > 0 && (
                    <span className="text-[10px] opacity-80 mt-1">
                      {faites}/{total}
                    </span>
                  )}
                </button>
              ) : (
                <div key={key} className="aspect-square" />
              )
            )}
          </div>
        </div>
      )}

      {rayonOuvert && (
        <RayonDetailScreen
          rayon={rayonOuvert}
          products={products}
          promos={promos}
          tasks={tasks}
          taskStatuses={taskStatuses}
          setTab={setTab}
          onClose={() => setRayonOuvert(null)}
        />
      )}
    </div>
  );
}

async function tacheCompletionSurScan(product, tasks, saveTasks) {
  if (!product || !product.aCompleter || !saveTasks) return;
  const aujourdhui = todayKey();
  if ((tasks || []).some((t) => t.produitId === product.id && t.date === aujourdhui)) return;
  const manquants = product.manquantsFiche && product.manquantsFiche.length > 0 ? product.manquantsFiche : ["quantité", "DDM"];
  const tache = {
    id: uid(),
    rayon: getProductRayons(product)[0] || "Général",
    label: `Compléter la fiche : ${product.nom} (${manquants.join(", ")})`,
    type: "occasionnelle",
    date: aujourdhui,
    heure: null,
    assignedTo: [],
    produitId: product.id,
    createdAt: new Date().toISOString(),
  };
  await saveTasks([...(tasks || []), tache]);
}

function QuickProductScan({ products, tasks, saveTasks, panic = false }) {
  const [showScan, setShowScan] = useState(false);
  const [fiche, setFiche] = useState(null);
  const [inconnu, setInconnu] = useState(null);

  const handleDetected = useCallback(
    (code) => {
      setShowScan(false);
      const trimmed = String(code).trim();
      const match = (products || []).find((p) => p.reference && p.reference.trim() === trimmed);
      if (match) {
        setInconnu(null);
        setFiche(match);
        tacheCompletionSurScan(match, tasks, saveTasks);
      } else {
        setFiche(null);
        setInconnu(trimmed);
      }
    },
    [products, tasks, saveTasks]
  );

  const fermer = () => {
    setFiche(null);
    setInconnu(null);
  };

  const ligne = (label, val) =>
    val ? (
      <div className="mb-2">
        <div style={{ color: COLORS.ardoise }} className="text-xs uppercase tracking-wide opacity-50">
          {label}
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm">
          {val}
        </div>
      </div>
    ) : null;

  return (
    <>
      <button
        onClick={() => setShowScan(true)}
        aria-label="Scan rapide d'un article"
        style={{ background: COLORS.vertClair, left: "50%", transform: "translateX(-50%)", zIndex: 45 }}
        className="fixed bottom-6 text-white rounded-full shadow-xl px-5 py-3.5 flex items-center gap-2 text-sm font-semibold"
      >
        <ScanLine size={20} /> Scan article
      </button>

      {showScan && <ScanModal onDetected={handleDetected} onClose={() => setShowScan(false)} />}

      {(fiche || inconnu) && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 60 }}
          onClick={fermer}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 400, maxHeight: "85vh" }}
            className="w-full p-6 shadow-2xl overflow-y-auto"
          >
            {fiche ? (
              <>
                <div className="flex items-start justify-between mb-3">
                  <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg font-bold pr-2">
                    {fiche.nom}
                  </div>
                  <button onClick={fermer}>
                    <X size={20} color={COLORS.ardoise} />
                  </button>
                </div>
                {fiche.antivol && (
                  <div
                    style={{ background: COLORS.tomate, color: "#fff" }}
                    className="rounded-lg p-3 mb-3 text-sm font-bold flex items-center gap-2"
                  >
                    <Lock size={16} className="shrink-0" /> ANTIVOL — {ANTIVOL_MESSAGE}
                  </div>
                )}
                {fiche.alerte && fiche.alerte.active && fiche.alerte.message && (
                  <div
                    style={
                      panic
                        ? { background: COLORS.tomate, color: "#fff" }
                        : { background: `${COLORS.tomate}18`, color: COLORS.tomate }
                    }
                    className={`rounded-lg p-3 mb-3 flex items-start gap-2 ${panic ? "text-base font-bold" : "text-sm"}`}
                  >
                    <AlertTriangle size={panic ? 24 : 16} className="shrink-0 mt-0.5" />
                    <div>
                      {panic && <div className="text-xs uppercase tracking-wide opacity-90">⚠ Alerte produit</div>}
                      {fiche.alerte.message}
                    </div>
                  </div>
                )}
                {ligne("Rayon", getProductRayons(fiche).join(", "))}
                {ligne("Référence", fiche.reference)}
                {ligne("Origine", fiche.origine)}
                {ligne("Allergènes", fiche.allergenes)}
                {ligne("DLC", fiche.dlc)}
                {ligne("Description", fiche.description)}
              </>
            ) : (
              <>
                <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.tomate }} className="text-lg font-bold mb-2">
                  Produit introuvable
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-sm opacity-80 mb-2">
                  Le code {inconnu} n'est pas dans la liste des produits.
                </div>
              </>
            )}
            <div className="flex gap-2 mt-4">
              <button
                onClick={() => {
                  fermer();
                  setShowScan(true);
                }}
                style={{ background: COLORS.vertClair }}
                className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium"
              >
                Scanner un autre
              </button>
              <button
                onClick={fermer}
                style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
                className="flex-1 rounded-lg py-2.5 text-sm font-medium"
              >
                Fermer
              </button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}

function QuickProductEdit({ me, products, saveProducts, tasks, saveTasks }) {
  const CHAMPS_LABELS = {
    nom: "Nom",
    reference: "Référence",
    origine: "Origine",
    allergenes: "Allergènes",
    description: "Description",
    dlc: "DLC",
  };
  const [showScan, setShowScan] = useState(false);
  const [editId, setEditId] = useState(null);
  const [inconnu, setInconnu] = useState(null);
  const [form, setForm] = useState(null);
  const [saving, setSaving] = useState(false);

  const handleDetected = useCallback(
    (code) => {
      setShowScan(false);
      const trimmed = String(code).trim();
      const match = (products || []).find((p) => p.reference && p.reference.trim() === trimmed);
      if (match) {
        tacheCompletionSurScan(match, tasks, saveTasks);
        setInconnu(null);
        setEditId(match.id);
        setForm({
          nom: match.nom || "",
          rayons: getProductRayons(match),
          origine: match.origine || "",
          allergenes: match.allergenes || "",
          description: match.description || "",
          dlc: match.dlc || "",
        });
      } else {
        setEditId(null);
        setForm(null);
        setInconnu(trimmed);
      }
    },
    [products, tasks, saveTasks]
  );

  const fermer = () => {
    setEditId(null);
    setForm(null);
    setInconnu(null);
  };

  const enregistrer = async () => {
    if (!form || !form.nom.trim() || saving) return;
    setSaving(true);
    try {
      const next = products.map((p) => {
        if (p.id !== editId) return p;
        const updated = {
          ...p,
          nom: form.nom.trim(),
          rayons: form.rayons,
          origine: form.origine.trim(),
          allergenes: form.allergenes.trim(),
          description: form.description.trim(),
          dlc: form.dlc || "",
        };
        delete updated.rayon;
        const changes = Object.keys(CHAMPS_LABELS)
          .filter((champ) => (p[champ] || "") !== (updated[champ] || ""))
          .map((champ) => ({ champ: CHAMPS_LABELS[champ], avant: p[champ] || "—", apres: updated[champ] || "—" }));
        const oldRayons = getProductRayons(p).join(", ");
        const newRayons = form.rayons.join(", ");
        if (oldRayons !== newRayons) {
          changes.push({ champ: "Rayons", avant: oldRayons || "—", apres: newRayons || "—" });
        }
        if (changes.length > 0) {
          updated.history = [...(p.history || []), { date: new Date().toISOString(), author: me.name, changes }];
        }
        return updated;
      });
      await saveProducts(next);
      fermer();
    } finally {
      setSaving(false);
    }
  };

  const champ = (label, key, props = {}) => (
    <div className="mb-3">
      <div style={{ color: COLORS.ardoise }} className="text-xs uppercase tracking-wide opacity-50 mb-1">
        {label}
      </div>
      <input
        value={form[key]}
        onChange={(e) => setForm((f) => ({ ...f, [key]: e.target.value }))}
        style={{ borderColor: `${COLORS.vert}33`, background: COLORS.card }}
        className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
        {...props}
      />
    </div>
  );

  return (
    <>
      <button
        onClick={() => setShowScan(true)}
        aria-label="Scanner un article pour modifier sa fiche"
        style={{ background: COLORS.moutarde, zIndex: 45 }}
        className="fixed bottom-6 right-4 text-white rounded-full shadow-xl w-14 h-14 flex items-center justify-center"
      >
        <Pencil size={22} />
      </button>

      {showScan && <ScanModal onDetected={handleDetected} onClose={() => setShowScan(false)} />}

      {(form || inconnu) && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 60 }}
          onClick={fermer}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 400, maxHeight: "88vh" }}
            className="w-full p-6 shadow-2xl overflow-y-auto"
          >
            {form ? (
              <>
                <div className="flex items-start justify-between mb-4">
                  <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg font-bold">
                    Modifier la fiche
                  </div>
                  <button onClick={fermer}>
                    <X size={20} color={COLORS.ardoise} />
                  </button>
                </div>
                {champ("Nom", "nom")}
                <div className="mb-3">
                  <div style={{ color: COLORS.ardoise }} className="text-xs uppercase tracking-wide opacity-50 mb-1">
                    Rayons
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {RAYONS.map((r) => {
                      const actif = form.rayons.includes(r);
                      return (
                        <button
                          key={r}
                          onClick={() =>
                            setForm((f) => ({
                              ...f,
                              rayons: actif ? f.rayons.filter((x) => x !== r) : [...f.rayons, r],
                            }))
                          }
                          style={{
                            background: actif ? COLORS.vert : COLORS.card,
                            color: actif ? "#fff" : COLORS.ardoise,
                            border: actif ? "none" : "1px solid #EBEBEB",
                          }}
                          className="rounded-full px-3 py-1 text-xs font-medium"
                        >
                          {r}
                        </button>
                      );
                    })}
                  </div>
                </div>
                {champ("Origine", "origine")}
                {champ("Allergènes", "allergenes")}
                {champ("DLC", "dlc", { type: "date" })}
                <div className="mb-4">
                  <div style={{ color: COLORS.ardoise }} className="text-xs uppercase tracking-wide opacity-50 mb-1">
                    Description
                  </div>
                  <textarea
                    value={form.description}
                    onChange={(e) => setForm((f) => ({ ...f, description: e.target.value }))}
                    rows={3}
                    style={{ borderColor: `${COLORS.vert}33`, background: COLORS.card }}
                    className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
                  />
                </div>
                <div className="flex gap-2">
                  <button
                    onClick={enregistrer}
                    disabled={saving || !form.nom.trim()}
                    style={{ background: COLORS.vert, opacity: saving || !form.nom.trim() ? 0.5 : 1 }}
                    className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium"
                  >
                    {saving ? "Enregistrement…" : "Enregistrer"}
                  </button>
                  <button
                    onClick={fermer}
                    style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
                    className="flex-1 rounded-lg py-2.5 text-sm font-medium"
                  >
                    Annuler
                  </button>
                </div>
              </>
            ) : (
              <>
                <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.tomate }} className="text-lg font-bold mb-2">
                  Produit introuvable
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-sm opacity-80 mb-4">
                  Le code {inconnu} n'est pas dans la liste des produits.
                </div>
                <button onClick={fermer} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium">
                  Fermer
                </button>
              </>
            )}
          </div>
        </div>
      )}
    </>
  );
}

function QuickTGScan({ me, products, saveProducts, tasks, saveTasks }) {
  const [showPicker, setShowPicker] = useState(false);
  const [tgOuvert, setTgOuvert] = useState(null);
  const tgRayons = RAYONS.filter((r) => r.toUpperCase().startsWith("TG"));

  if (tgOuvert) {
    return (
      <TGUpdateScreen
        rayonTG={tgOuvert}
        me={me}
        products={products}
        saveProducts={saveProducts}
        tasks={tasks}
        saveTasks={saveTasks}
        onExit={() => setTgOuvert(null)}
      />
    );
  }

  return (
    <>
      <button
        onClick={() => setShowPicker(true)}
        aria-label="Scanner une tête de gondole"
        style={{ background: COLORS.vert, zIndex: 45 }}
        className="fixed bottom-6 left-4 text-white rounded-full shadow-xl w-14 h-14 flex flex-col items-center justify-center"
      >
        <ScanLine size={18} />
        <span className="text-[10px] font-bold leading-none mt-0.5">TG</span>
      </button>

      {showPicker && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 60 }}
          onClick={() => setShowPicker(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 380, maxHeight: "80vh" }}
            className="w-full p-6 shadow-2xl overflow-y-auto"
          >
            <div className="flex items-center justify-between mb-3">
              <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg font-bold">
                Quelle TG scanner ?
              </div>
              <button onClick={() => setShowPicker(false)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>
            {tgRayons.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-50 italic">
                Aucune TG créée. Le chef peut en créer dans Chefmaster → TG.
              </div>
            )}
            {tgRayons.map((tg) => {
              const count = products.filter((p) => getProductRayons(p).includes(tg)).length;
              return (
                <button
                  key={tg}
                  onClick={() => {
                    setShowPicker(false);
                    setTgOuvert(tg);
                  }}
                  style={{ background: COLORS.card, border: "1px solid #EBEBEB" }}
                  className="w-full rounded-xl p-3 mb-2 flex items-center justify-between text-left"
                >
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                      {tg}
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      {count} produit{count > 1 ? "s" : ""} actuellement
                    </div>
                  </div>
                  <ScanLine size={18} color={COLORS.vert} />
                </button>
              );
            })}
          </div>
        </div>
      )}
    </>
  );
}

function FloatingPlanWindow({ tasks, taskStatuses, setTab, products, promos, planGrid, onClose }) {
  const largeur = Math.min(typeof window !== "undefined" ? window.innerWidth - 24 : 360, 380);
  const [pos, setPos] = useState(() => ({
    x: Math.max(8, ((typeof window !== "undefined" ? window.innerWidth : 400) - largeur) / 2),
    y: 70,
  }));
  const dragRef = useRef(null);

  const onPointerDown = (e) => {
    dragRef.current = { dx: e.clientX - pos.x, dy: e.clientY - pos.y };
    try {
      e.currentTarget.setPointerCapture(e.pointerId);
    } catch (err) {}
  };
  const onPointerMove = (e) => {
    if (!dragRef.current) return;
    const maxX = window.innerWidth - largeur - 4;
    const maxY = window.innerHeight - 60;
    setPos({
      x: Math.min(Math.max(4, e.clientX - dragRef.current.dx), Math.max(4, maxX)),
      y: Math.min(Math.max(4, e.clientY - dragRef.current.dy), Math.max(4, maxY)),
    });
  };
  const onPointerUp = () => {
    dragRef.current = null;
  };

  return (
    <div
      style={{
        position: "fixed",
        left: pos.x,
        top: pos.y,
        width: largeur,
        zIndex: 50,
        background: COLORS.creme,
        borderRadius: 16,
        boxShadow: "0 12px 40px rgba(0,0,0,0.3)",
        border: "1px solid #EBEBEB",
        display: "flex",
        flexDirection: "column",
        maxHeight: "65vh",
      }}
    >
      <div
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={onPointerUp}
        style={{ background: COLORS.vert, touchAction: "none", cursor: "grab", borderRadius: "16px 16px 0 0" }}
        className="px-4 py-3 flex items-center justify-between text-white select-none"
      >
        <div className="flex items-center gap-2 text-sm font-semibold">
          <MapPin size={16} /> Plan du magasin
          <span className="text-xs font-normal opacity-70">· glisse pour déplacer</span>
        </div>
        <button
          onPointerDown={(e) => e.stopPropagation()}
          onClick={onClose}
          aria-label="Fermer le plan"
        >
          <X size={18} />
        </button>
      </div>
      <div className="p-3 overflow-y-auto">
        <PlanMagasinTab
          tasks={tasks}
          taskStatuses={taskStatuses}
          setTab={setTab}
          products={products}
          promos={promos}
          planGrid={planGrid}
        />
      </div>
    </div>
  );
}

const STAND_CHECKLIST_DEFAUT = [
  { id: "o1", moment: "ouverture", label: "Installer le stand et vérifier le matériel" },
  { id: "o2", moment: "ouverture", label: "Contrôler la propreté du stand" },
  { id: "o3", moment: "ouverture", label: "Sortir les produits et vérifier les DDM" },
  { id: "o4", moment: "ouverture", label: "Préparer les dégustations" },
  { id: "f1", moment: "fermeture", label: "Ranger les produits (chambre froide / réserve)" },
  { id: "f2", moment: "fermeture", label: "Nettoyer le stand" },
  { id: "f3", moment: "fermeture", label: "Jeter les produits de dégustation ouverts" },
  { id: "f4", moment: "fermeture", label: "Noter les quantités et les retours clients" },
];

function StandModeScreen({ me, tasks, saveTasks, taskStatuses, saveTaskStatuses, products, saveProducts, standData, saveStandData, onClose }) {
  const [section, setSection] = useState("jour");
  const [confirmQuitter, setConfirmQuitter] = useState(false);
  const [editProduit, setEditProduit] = useState(null); // { id, quantite, ddms }
  const [formDegust, setFormDegust] = useState({ produit: "", quantite: "", retours: "" });
  const [nouvelItem, setNouvelItem] = useState({ moment: "ouverture", label: "" });
  const [gestionListe, setGestionListe] = useState(false);

  const today = todayKey();
  const jourAujourdhui = todayJour();
  const peutGererListe = me.role === "Chef" || me.role === "Second";
  const data = standData || {};
  const checklist = data.checklist && data.checklist.length > 0 ? data.checklist : STAND_CHECKLIST_DEFAUT;
  const jourData = (data.days && data.days[today]) || { checks: {}, degustations: [], objectif: "", realise: 0 };

  const majJour = async (patch) => {
    const days = { ...(data.days || {}), [today]: { ...jourData, ...patch } };
    // on ne garde que les 45 derniers jours
    const cles = Object.keys(days).sort().slice(-45);
    const garde = {};
    cles.forEach((k) => (garde[k] = days[k]));
    await saveStandData({ ...data, days: garde });
  };
  const majChecklist = async (liste) => {
    await saveStandData({ ...data, checklist: liste });
  };

  // ---- tâches du stand + progression
  const tachesStand = tasks
    .filter((t) => t.rayon === "Stand" && isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }))
    .sort((a, b) => (a.status.done === b.status.done ? 0 : a.status.done ? 1 : -1));
  const basculerTache = async (t) => {
    const patch = { done: !t.status.done, doneBy: !t.status.done ? me.name : null };
    const exists = taskStatuses.some((x) => x.taskId === t.id && x.date === today);
    const next = exists
      ? taskStatuses.map((x) => (x.taskId === t.id && x.date === today ? { ...x, ...patch } : x))
      : [...taskStatuses, { taskId: t.id, date: today, claimedBy: null, done: false, doneBy: null, ...patch }];
    await saveTaskStatuses(next);
  };
  const totalItems = tachesStand.length + checklist.length;
  const faits = tachesStand.filter((t) => t.status.done).length + checklist.filter((c) => jourData.checks && jourData.checks[c.id]).length;
  const pct = totalItems > 0 ? Math.round((faits / totalItems) * 100) : 0;
  const couleurPct = pct < 15 ? "#C1291E" : pct < 50 ? "#EA580C" : pct < 75 ? "#FFB400" : "#16A34A";

  const basculerCheck = (id) => majJour({ checks: { ...(jourData.checks || {}), [id]: !(jourData.checks || {})[id] } });

  // ---- produits du stand
  const produitsStand = products
    .filter((p) => getProductRayons(p).includes("Stand"))
    .map((p) => {
      const dates = (p.ddms || []).map((d) => d.date).filter(Boolean).sort();
      const prochaine = dates[0] || p.dlc || "";
      return { ...p, prochaine, jours: prochaine ? joursRestants(prochaine, today) : null };
    })
    .sort((a, b) => {
      if (a.jours === null && b.jours === null) return (a.nom || "").localeCompare(b.nom || "");
      if (a.jours === null) return 1;
      if (b.jours === null) return -1;
      return a.jours - b.jours;
    });
  const aSurveiller = produitsStand.filter((p) => p.jours !== null && p.jours <= 3);
  const alertesStand = produitsStand.filter((p) => produitAAlerte(p));

  const enregistrerProduit = async () => {
    if (!editProduit) return;
    const ddms = editProduit.ddms.filter((d) => d.date);
    const quantite = String(editProduit.quantite || "").trim();
    const premiere = ddms.map((d) => d.date).sort()[0] || "";
    await saveProducts(
      products.map((p) =>
        p.id === editProduit.id
          ? { ...p, quantite, ddms, dlc: premiere || p.dlc || "", aCompleter: p.aCompleter && !(quantite && ddms.length > 0) ? true : false }
          : p
      )
    );
    setEditProduit(null);
  };

  // ---- dégustations
  const degustations = jourData.degustations || [];
  const ajouterDegust = async () => {
    if (!formDegust.produit.trim()) return;
    const entree = {
      id: uid(),
      produit: formDegust.produit.trim(),
      quantite: formDegust.quantite.trim(),
      retours: formDegust.retours.trim(),
      by: me.name,
      at: new Date().toISOString(),
    };
    await majJour({ degustations: [entree, ...degustations] });
    setFormDegust({ produit: "", quantite: "", retours: "" });
  };

  // ---- ventes
  const objectif = Number(jourData.objectif) || 0;
  const realise = Number(jourData.realise) || 0;
  const pctObjectif = objectif > 0 ? Math.min(100, Math.round((realise / objectif) * 100)) : 0;
  const couleurObjectif = pctObjectif < 15 ? "#C1291E" : pctObjectif < 50 ? "#EA580C" : pctObjectif < 75 ? "#FFB400" : "#16A34A";

  const sections = [
    { id: "jour", label: "Aujourd'hui" },
    { id: "produits", label: "Produits" },
    { id: "degust", label: "Dégustations" },
    { id: "ventes", label: "Ventes" },
  ];

  const carte = { background: COLORS.card, border: "1px solid #EBEBEB" };
  const titreBloc = (txt) => (
    <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2 mt-4">
      {txt}
    </div>
  );

  const ligneCheck = (c) => {
    const fait = !!(jourData.checks && jourData.checks[c.id]);
    return (
      <div key={c.id} className="flex items-center gap-2 mb-2">
        <button
          onClick={() => basculerCheck(c.id)}
          style={{ ...carte, background: fait ? `${COLORS.vertClair}18` : COLORS.card }}
          className="flex-1 rounded-xl p-3 flex items-center gap-3 text-left"
        >
          <div
            style={{
              background: fait ? COLORS.vertClair : "transparent",
              border: `2px solid ${fait ? COLORS.vertClair : "#C9C9C9"}`,
            }}
            className="w-6 h-6 rounded-md flex items-center justify-center shrink-0"
          >
            {fait && <Check size={16} color="#fff" />}
          </div>
          <span style={{ color: COLORS.ardoise, textDecoration: fait ? "line-through" : "none" }} className="text-sm">
            {c.label}
          </span>
        </button>
        {gestionListe && (
          <button onClick={() => majChecklist(checklist.filter((x) => x.id !== c.id))} aria-label="Retirer">
            <Trash2 size={15} color={COLORS.tomate} />
          </button>
        )}
      </div>
    );
  };

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            Mode Stand
          </div>
          <div className="text-xs opacity-90">
            {faits} / {totalItems} fait{faits > 1 ? "s" : ""} · {pct}%
          </div>
        </div>
        <button onClick={() => setConfirmQuitter(true)} className="text-white" aria-label="Quitter le mode">
          <X size={22} />
        </button>
      </div>

      <div className="flex gap-1.5 px-4 pt-3 overflow-x-auto">
        {sections.map((x) => (
          <button
            key={x.id}
            onClick={() => setSection(x.id)}
            style={{
              background: section === x.id ? COLORS.vert : COLORS.card,
              color: section === x.id ? "#fff" : COLORS.ardoise,
              border: section === x.id ? "none" : "1px solid #EBEBEB",
            }}
            className="shrink-0 rounded-full px-4 py-1.5 text-xs font-medium"
          >
            {x.label}
          </button>
        ))}
      </div>

      <div className="flex-1 overflow-y-auto px-4 pb-28">
        {alertesStand.length > 0 && (
          <div style={{ border: `3px solid ${COLORS.tomate}`, background: `${COLORS.tomate}12` }} className="rounded-2xl p-3 mt-4">
            <div style={{ color: COLORS.tomate }} className="flex items-center gap-2 text-sm font-extrabold uppercase tracking-wide mb-2">
              <AlertTriangle size={18} /> Alertes sur le stand ({alertesStand.length})
            </div>
            {alertesStand.map((p) => (
              <div key={p.id} style={{ background: COLORS.tomate }} className="rounded-lg p-2.5 mb-1.5 text-white">
                <div className="text-sm font-bold">{p.nom}</div>
                {p.antivol && (
                  <div className="text-xs font-bold flex items-center gap-1">
                    <Lock size={12} /> ANTIVOL
                  </div>
                )}
                {produitAMessageAlerte(p) && <div className="text-xs">{p.alerte.message}</div>}
              </div>
            ))}
          </div>
        )}

        {section === "jour" && (
          <div>
            <div style={{ background: couleurPct }} className="rounded-2xl p-4 mt-4 text-white text-center">
              <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-4xl font-extrabold">
                {pct}%
              </div>
              <div className="text-sm opacity-95">du stand fait aujourd'hui</div>
            </div>

            {aSurveiller.length > 0 && (
              <div style={{ background: `${COLORS.moutarde}18`, borderLeft: `4px solid ${COLORS.moutarde}` }} className="rounded-xl p-3 mt-4">
                <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold mb-1">
                  {aSurveiller.length} produit{aSurveiller.length > 1 ? "s" : ""} à vérifier (DDM proche)
                </div>
                <button onClick={() => setSection("produits")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                  Voir les produits →
                </button>
              </div>
            )}

            <div className="flex items-center justify-between">
              {titreBloc("Ouverture")}
              {peutGererListe && (
                <button onClick={() => setGestionListe(!gestionListe)} style={{ color: COLORS.vert }} className="text-xs font-medium mt-4">
                  {gestionListe ? "Terminé" : "Modifier la liste"}
                </button>
              )}
            </div>
            {checklist.filter((c) => c.moment === "ouverture").map(ligneCheck)}

            {titreBloc("Fermeture")}
            {checklist.filter((c) => c.moment === "fermeture").map(ligneCheck)}

            {gestionListe && (
              <div style={carte} className="rounded-xl p-3 mt-2">
                <div className="flex gap-2 mb-2">
                  {["ouverture", "fermeture"].map((m) => (
                    <button
                      key={m}
                      onClick={() => setNouvelItem({ ...nouvelItem, moment: m })}
                      style={{
                        background: nouvelItem.moment === m ? COLORS.vert : "transparent",
                        color: nouvelItem.moment === m ? "#fff" : COLORS.ardoise,
                        borderColor: `${COLORS.vert}55`,
                      }}
                      className="flex-1 border rounded-full py-1 text-xs font-medium"
                    >
                      {m === "ouverture" ? "Ouverture" : "Fermeture"}
                    </button>
                  ))}
                </div>
                <div className="flex gap-2">
                  <input
                    value={nouvelItem.label}
                    onChange={(e) => setNouvelItem({ ...nouvelItem, label: e.target.value })}
                    placeholder="Nouvelle étape…"
                    style={{ borderColor: `${COLORS.vert}33` }}
                    className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
                  />
                  <button
                    onClick={() => {
                      if (!nouvelItem.label.trim()) return;
                      majChecklist([...checklist, { id: uid(), moment: nouvelItem.moment, label: nouvelItem.label.trim() }]);
                      setNouvelItem({ ...nouvelItem, label: "" });
                    }}
                    style={{ background: COLORS.vert }}
                    className="text-white rounded-lg px-3"
                    aria-label="Ajouter"
                  >
                    <Plus size={16} />
                  </button>
                </div>
              </div>
            )}

            {titreBloc("Tâches du stand")}
            {tachesStand.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
                Aucune tâche du stand aujourd'hui.
              </div>
            )}
            {tachesStand.map((t) => (
              <button
                key={t.id}
                onClick={() => basculerTache(t)}
                style={{ ...carte, background: t.status.done ? `${COLORS.vertClair}18` : COLORS.card }}
                className="w-full rounded-xl p-3 mb-2 flex items-center gap-3 text-left"
              >
                <div
                  style={{
                    background: t.status.done ? COLORS.vertClair : "transparent",
                    border: `2px solid ${t.status.done ? COLORS.vertClair : "#C9C9C9"}`,
                  }}
                  className="w-6 h-6 rounded-md flex items-center justify-center shrink-0"
                >
                  {t.status.done && <Check size={16} color="#fff" />}
                </div>
                <span style={{ color: COLORS.ardoise, textDecoration: t.status.done ? "line-through" : "none" }} className="text-sm">
                  {t.priorite ? "❗ " : ""}
                  {t.label}
                </span>
              </button>
            ))}
          </div>
        )}

        {section === "produits" && (
          <div>
            {titreBloc(`Produits du stand (${produitsStand.length})`)}
            {produitsStand.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
                Aucun produit dans le rayon Stand. Utilise « Création du répertoire » avec le rayon Stand pour en ajouter.
              </div>
            )}
            {produitsStand.map((p) => {
              const couleurJ = p.jours === null ? COLORS.ardoise : p.jours < 0 ? COLORS.tomate : p.jours <= 3 ? "#EA580C" : COLORS.vert;
              return (
                <button
                  key={p.id}
                  onClick={() =>
                    setEditProduit({ id: p.id, nom: p.nom, quantite: p.quantite || "", ddms: (p.ddms || []).map((d) => ({ ...d })) })
                  }
                  style={carte}
                  className="w-full rounded-xl p-3 mb-2 text-left"
                >
                  <div className="flex items-center justify-between gap-2">
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                      {p.nom}
                    </div>
                    {p.antivol && <Lock size={14} color={COLORS.tomate} />}
                  </div>
                  <div className="text-xs flex flex-wrap gap-x-3 mt-0.5">
                    <span style={{ color: COLORS.ardoise }} className="opacity-60">
                      Quantité : {p.quantite || "—"}
                    </span>
                    <span style={{ color: couleurJ }} className="font-medium">
                      {p.jours === null
                        ? "DDM non renseignée"
                        : p.jours < 0
                        ? `DDM dépassée (${p.prochaine})`
                        : p.jours === 0
                        ? "DDM aujourd'hui"
                        : `DDM dans ${p.jours} j (${p.prochaine})`}
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        )}

        {section === "degust" && (
          <div>
            {titreBloc("Nouvelle dégustation")}
            <div style={carte} className="rounded-2xl p-3">
              {produitsStand.length > 0 && (
                <select
                  value=""
                  onChange={(e) => e.target.value && setFormDegust({ ...formDegust, produit: e.target.value })}
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
                >
                  <option value="">Choisir un produit du stand…</option>
                  {produitsStand.map((p) => (
                    <option key={p.id} value={p.nom}>
                      {p.nom}
                    </option>
                  ))}
                </select>
              )}
              <input
                value={formDegust.produit}
                onChange={(e) => setFormDegust({ ...formDegust, produit: e.target.value })}
                placeholder="Produit dégusté"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
              />
              <input
                value={formDegust.quantite}
                onChange={(e) => setFormDegust({ ...formDegust, quantite: e.target.value })}
                placeholder="Quantité utilisée (ex: 2 pots)"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
              />
              <textarea
                value={formDegust.retours}
                onChange={(e) => setFormDegust({ ...formDegust, retours: e.target.value })}
                placeholder="Retours des clients (facultatif)"
                rows={2}
                style={{ borderColor: `${COLORS.vert}33` }}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
              />
              <button
                onClick={ajouterDegust}
                disabled={!formDegust.produit.trim()}
                style={{ background: COLORS.vert, opacity: formDegust.produit.trim() ? 1 : 0.5 }}
                className="w-full text-white rounded-lg py-2 text-sm font-medium"
              >
                Enregistrer la dégustation
              </button>
            </div>

            {titreBloc(`Dégustations du jour (${degustations.length})`)}
            {degustations.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
                Aucune dégustation enregistrée aujourd'hui.
              </div>
            )}
            {degustations.map((d) => (
              <div key={d.id} style={carte} className="rounded-xl p-3 mb-2">
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                      {d.produit}
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      {new Date(d.at).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })} · {d.by}
                      {d.quantite ? ` · ${d.quantite}` : ""}
                    </div>
                    {d.retours && (
                      <div style={{ color: COLORS.ardoise }} className="text-xs mt-1 italic">
                        « {d.retours} »
                      </div>
                    )}
                  </div>
                  <button onClick={() => majJour({ degustations: degustations.filter((x) => x.id !== d.id) })} aria-label="Supprimer">
                    <Trash2 size={14} color={COLORS.tomate} />
                  </button>
                </div>
              </div>
            ))}
          </div>
        )}

        {section === "ventes" && (
          <div>
            <div style={{ background: objectif > 0 ? couleurObjectif : COLORS.vert }} className="rounded-2xl p-4 mt-4 text-white text-center">
              <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-4xl font-extrabold">
                {realise}
                {objectif > 0 ? ` / ${objectif}` : ""}
              </div>
              <div className="text-sm opacity-95">
                {objectif > 0 ? `${pctObjectif}% de l'objectif du jour` : "Définis un objectif du jour ci-dessous"}
              </div>
              {objectif > 0 && (
                <div className="h-2 rounded-full mt-3" style={{ background: "rgba(255,255,255,0.35)" }}>
                  <div className="h-2 rounded-full bg-white" style={{ width: `${pctObjectif}%` }} />
                </div>
              )}
            </div>

            {titreBloc("Réalisé aujourd'hui")}
            <div className="flex items-center gap-3 justify-center">
              <button
                onClick={() => majJour({ realise: Math.max(0, realise - 1) })}
                style={{ background: COLORS.card, border: "1px solid #EBEBEB", color: COLORS.ardoise }}
                className="w-12 h-12 rounded-full text-xl font-bold"
                aria-label="Moins un"
              >
                −
              </button>
              <input
                value={jourData.realise}
                onChange={(e) => majJour({ realise: e.target.value.replace(/[^0-9]/g, "") })}
                inputMode="numeric"
                style={{ borderColor: `${COLORS.vert}33`, width: 90 }}
                className="border rounded-lg px-3 py-2 text-center text-lg font-semibold outline-none"
              />
              <button
                onClick={() => majJour({ realise: realise + 1 })}
                style={{ background: COLORS.vert }}
                className="w-12 h-12 rounded-full text-xl font-bold text-white"
                aria-label="Plus un"
              >
                +
              </button>
            </div>

            {titreBloc("Objectif du jour")}
            <input
              value={jourData.objectif}
              onChange={(e) => majJour({ objectif: e.target.value.replace(/[^0-9]/g, "") })}
              inputMode="numeric"
              placeholder="Ex: 40 ventes"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mt-2">
              Compte au choix des ventes, portions ou produits préparés : l'important est de garder la même unité sur la journée.
            </div>
          </div>
        )}
      </div>

      <QuickProductScan products={products} tasks={tasks} saveTasks={saveTasks} />

      {editProduit && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 60 }}
          onClick={() => setEditProduit(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 380, maxHeight: "85vh" }}
            className="w-full p-5 shadow-2xl overflow-y-auto"
          >
            <div className="flex items-start justify-between mb-3">
              <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-base font-bold pr-2">
                {editProduit.nom}
              </div>
              <button onClick={() => setEditProduit(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Quantité
            </div>
            <input
              value={editProduit.quantite}
              onChange={(e) => setEditProduit({ ...editProduit, quantite: e.target.value })}
              inputMode="numeric"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
            />
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              DDM (une ou plusieurs)
            </div>
            {editProduit.ddms.map((d, i) => (
              <div key={i} className="flex gap-2 mb-2 items-center">
                <input
                  type="date"
                  value={d.date || ""}
                  onChange={(e) =>
                    setEditProduit({ ...editProduit, ddms: editProduit.ddms.map((x, j) => (j === i ? { ...x, date: e.target.value } : x)) })
                  }
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="flex-1 border rounded-lg px-2 py-2 text-sm outline-none"
                />
                <input
                  value={d.qte || ""}
                  onChange={(e) =>
                    setEditProduit({ ...editProduit, ddms: editProduit.ddms.map((x, j) => (j === i ? { ...x, qte: e.target.value } : x)) })
                  }
                  placeholder="Qté"
                  inputMode="numeric"
                  style={{ borderColor: `${COLORS.vert}33`, width: 64 }}
                  className="border rounded-lg px-2 py-2 text-sm outline-none"
                />
                <button onClick={() => setEditProduit({ ...editProduit, ddms: editProduit.ddms.filter((_, j) => j !== i) })} aria-label="Retirer">
                  <Trash2 size={15} color={COLORS.tomate} />
                </button>
              </div>
            ))}
            <button
              onClick={() => setEditProduit({ ...editProduit, ddms: [...editProduit.ddms, { date: "", qte: "" }] })}
              style={{ borderColor: COLORS.vert, color: COLORS.vert }}
              className="w-full border-2 border-dashed rounded-lg py-2 text-xs font-medium mb-4 flex items-center justify-center gap-1"
            >
              <Plus size={13} /> Ajouter une DDM
            </button>
            <button onClick={enregistrerProduit} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium">
              Enregistrer
            </button>
          </div>
        </div>
      )}

      {confirmQuitter && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 70 }}
          onClick={() => setConfirmQuitter(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 360 }}
            className="w-full p-6 shadow-2xl text-center"
          >
            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-2">
              Quitter le mode Stand ?
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-sm opacity-70 mb-5">
              Es-tu sûr de vouloir quitter ce mode ?
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => setConfirmQuitter(false)}
                style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
                className="flex-1 rounded-lg py-2.5 text-sm font-medium"
              >
                Non, rester
              </button>
              <button
                onClick={() => {
                  setConfirmQuitter(false);
                  onClose();
                }}
                style={{ background: COLORS.vert }}
                className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium"
              >
                Oui, quitter
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function SundayModeScreen({ me, tasks, saveTasks, taskStatuses, saveTaskStatuses, products, onClose }) {
  const [confirmQuitter, setConfirmQuitter] = useState(false);
  const today = todayKey();
  const jourAujourdhui = todayJour();

  const liste = tasks
    .filter((t) => isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }))
    .sort((a, b) => {
      if (a.status.done !== b.status.done) return a.status.done ? 1 : -1;
      if (!!a.priorite !== !!b.priorite) return a.priorite ? -1 : 1;
      return (a.heure || "99:99").localeCompare(b.heure || "99:99");
    });
  const faites = liste.filter((t) => t.status.done).length;
  const pct = liste.length > 0 ? Math.round((faites / liste.length) * 100) : 0;
  const couleur = pct < 15 ? "#C1291E" : pct < 50 ? "#EA580C" : pct < 75 ? "#FFB400" : "#16A34A";

  const alertes = (products || []).filter((p) => produitAAlerte(p));

  const basculer = async (t) => {
    const patch = { done: !t.status.done, doneBy: !t.status.done ? me.name : null };
    const exists = taskStatuses.some((s) => s.taskId === t.id && s.date === today);
    const next = exists
      ? taskStatuses.map((s) => (s.taskId === t.id && s.date === today ? { ...s, ...patch } : s))
      : [...taskStatuses, { taskId: t.id, date: today, claimedBy: null, done: false, doneBy: null, ...patch }];
    await saveTaskStatuses(next);
  };

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.tomate }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold text-white">
          Mode Dimanche
        </div>
        <button onClick={() => setConfirmQuitter(true)} className="text-white" aria-label="Quitter le mode">
          <X size={22} />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4 pb-28">
        <div style={{ background: couleur }} className="rounded-2xl p-5 mb-4 text-white text-center">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-5xl font-extrabold">
            {pct}%
          </div>
          <div className="text-sm opacity-95">
            {faites} / {liste.length} tâche{liste.length > 1 ? "s" : ""} faite{faites > 1 ? "s" : ""}
          </div>
        </div>

        {alertes.length > 0 && (
          <div style={{ border: `3px solid ${COLORS.tomate}`, background: `${COLORS.tomate}12` }} className="rounded-2xl p-3 mb-4">
            <div style={{ color: COLORS.tomate }} className="flex items-center gap-2 text-sm font-extrabold uppercase tracking-wide mb-2">
              <AlertTriangle size={20} /> Alertes produits ({alertes.length})
            </div>
            {alertes.map((p) => (
              <div key={p.id} style={{ background: COLORS.tomate }} className="rounded-lg p-3 mb-2 text-white">
                <div className="text-sm font-bold">{p.nom}</div>
                {p.antivol && (
                  <div className="text-sm font-bold flex items-center gap-1">
                    <Lock size={13} /> ANTIVOL
                  </div>
                )}
                {produitAMessageAlerte(p) && <div className="text-sm">{p.alerte.message}</div>}
              </div>
            ))}
          </div>
        )}

        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Tâches du jour
        </div>
        {liste.length === 0 && (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
            Aucune tâche aujourd'hui.
          </div>
        )}
        {liste.map((t) => (
          <button
            key={t.id}
            onClick={() => basculer(t)}
            style={{
              background: t.status.done ? `${COLORS.vertClair}18` : COLORS.card,
              border: t.priorite && !t.status.done ? `2px solid ${COLORS.tomate}` : "1px solid #EBEBEB",
            }}
            className="w-full rounded-xl p-3 mb-2 flex items-center gap-3 text-left"
          >
            <div
              style={{
                background: t.status.done ? COLORS.vertClair : "transparent",
                border: `2px solid ${t.status.done ? COLORS.vertClair : "#C9C9C9"}`,
              }}
              className="w-7 h-7 rounded-md flex items-center justify-center shrink-0"
            >
              {t.status.done && <Check size={18} color="#fff" />}
            </div>
            <div className="flex-1">
              <div
                style={{ color: COLORS.ardoise, textDecoration: t.status.done ? "line-through" : "none" }}
                className="text-sm font-medium"
              >
                {t.priorite ? "❗ " : ""}
                {t.label}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
                {t.rayon}
                {t.heure ? ` · ${t.heure}` : ""}
              </div>
            </div>
          </button>
        ))}
      </div>

      <QuickProductScan products={products} tasks={tasks} saveTasks={saveTasks} panic />

      {confirmQuitter && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 70 }}
          onClick={() => setConfirmQuitter(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 360 }}
            className="w-full p-6 shadow-2xl text-center"
          >
            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-2">
              Quitter le mode Dimanche ?
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-sm opacity-70 mb-5">
              Es-tu sûr de vouloir quitter ce mode ?
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => setConfirmQuitter(false)}
                style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
                className="flex-1 rounded-lg py-2.5 text-sm font-medium"
              >
                Non, rester
              </button>
              <button
                onClick={() => {
                  setConfirmQuitter(false);
                  onClose();
                }}
                style={{ background: COLORS.tomate }}
                className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium"
              >
                Oui, quitter
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function ModeHubScreen({ mode, me, tasks, taskStatuses, products, saveProducts, saveTasks, inventaires, saveInventaires, onEnterInventoryMode, promos, reappro, planGrid, setTab, onOpenReappro, onOpenQuickAdd, onOpenRepertoire, onOpenReception, onClose }) {
  const [rayonOuvert, setRayonOuvert] = useState(null);
  const [rayonFiltre, setRayonFiltre] = useState(null);
  const [confirmQuitter, setConfirmQuitter] = useState(false);
  const [planOuvert, setPlanOuvert] = useState(false);
  const today = todayKey();
  const jourAujourdhui = todayJour();

  const MODES = {
    livraison: { label: "Livraison", color: COLORS.moutarde, icon: Package },
    reassort: { label: "Réassort", color: COLORS.vertClair, icon: ShoppingBasket },
    stand: { label: "Stand", color: COLORS.vert, icon: MapPin },
  };
  const infosMode = MODES[mode];

  const rayonAffiche = mode === "stand" ? "Stand" : rayonFiltre || me.rayon;
  const tachesRayon = tasks
    .filter((t) => (rayonAffiche === "__tous__" || t.rayon === rayonAffiche) && isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }))
    .sort((a, b) => (a.status.done === b.status.done ? 0 : a.status.done ? 1 : -1));

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: infosMode.color }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white flex items-center gap-2">
          <infosMode.icon size={20} />
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            Mode {infosMode.label}
          </div>
        </div>
        <button onClick={() => setConfirmQuitter(true)} className="text-white" aria-label="Quitter le mode">
          <X size={22} />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        <InventaireAssigneBanner
          me={me}
          inventaires={inventaires}
          saveInventaires={saveInventaires}
          onEnterInventoryMode={onEnterInventoryMode}
        />
        {mode === "livraison" && (
          <>
            <div style={{ color: COLORS.ardoise, background: `${COLORS.moutarde}15` }} className="rounded-lg p-3 mb-4 text-xs">
              Ton statut « Livraison » est maintenant visible par le chef.
            </div>
            <button
              onClick={() => {
                onOpenQuickAdd();
                onClose();
              }}
              style={{ background: COLORS.moutarde }}
              className="w-full text-white rounded-lg py-3 text-sm font-medium flex items-center justify-center gap-2 mb-3"
            >
              <ScanLine size={16} /> Ajout rapide — scanner les produits livrés
            </button>
            <button
              onClick={() => onOpenReception()}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-lg py-3 text-sm font-medium flex items-center justify-center gap-2 mb-3"
            >
              <FileSpreadsheet size={16} /> Réceptionner une livraison (bon Excel + scan)
            </button>
          </>
        )}

        {mode === "reassort" && (
          <>
            <div style={{ background: COLORS.vertClair }} className="rounded-2xl p-5 mb-4 text-white text-center">
              <ShoppingBasket size={32} className="mx-auto mb-2" />
              <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-3xl font-bold">
                {(reappro || []).filter((r) => !r.checked).length}
              </div>
              <div className="text-xs opacity-90 mb-4">article(s) à réapprovisionner</div>
              <button
                onClick={() => onOpenReappro()}
                style={{ color: COLORS.vertClair }}
                className="w-full bg-white rounded-lg py-3 text-sm font-semibold flex items-center justify-center gap-2"
              >
                <ShoppingBasket size={16} /> Ouvrir la liste de réapprovisionnement
              </button>
            </div>
            <button
              onClick={() => setPlanOuvert(true)}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-lg py-3 text-sm font-medium flex items-center justify-center gap-2 mb-5"
            >
              <MapPin size={16} /> Ouvrir le plan du magasin
            </button>
          </>
        )}

        {mode === "stand" && (
          <button
            onClick={() => setRayonOuvert("Stand")}
            style={{ background: COLORS.vert }}
            className="w-full text-white rounded-lg py-3 text-sm font-medium flex items-center justify-center gap-2 mb-4"
          >
            <MapPin size={16} /> Voir la fiche du rayon Stand
          </button>
        )}

        <button
          onClick={() => onOpenRepertoire && onOpenRepertoire()}
          style={{ borderColor: infosMode.color, color: infosMode.color }}
          className="w-full border-2 rounded-lg py-2.5 text-sm font-medium flex items-center justify-center gap-2 mb-4"
        >
          <Barcode size={16} /> Création du répertoire
        </button>

        <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
          Tâches du jour — {rayonAffiche === "__tous__" ? "Tous les rayons" : rayonAffiche}
        </div>
        {mode === "reassort" && (
          <div className="flex gap-2 overflow-x-auto pb-2 mb-2">
            {["__tous__", ...RAYONS].map((r) => {
              const actif = rayonAffiche === r;
              return (
                <button
                  key={r}
                  onClick={() => setRayonFiltre(r)}
                  style={{
                    background: actif ? COLORS.vertClair : COLORS.card,
                    color: actif ? "#fff" : COLORS.ardoise,
                    border: actif ? "none" : "1px solid #EBEBEB",
                  }}
                  className="shrink-0 rounded-full px-3 py-1.5 text-xs font-medium"
                >
                  {r === "__tous__" ? "Tous" : r}
                </button>
              );
            })}
          </div>
        )}
        {tachesRayon.length === 0 ? (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-2">
            Aucune tâche prévue aujourd'hui pour ce rayon.
          </div>
        ) : (
          tachesRayon.map((t) => (
            <Etiquette key={t.id} accent={t.status.done ? COLORS.vertClair : COLORS.moutarde} className="mb-2 p-3">
              <div className="flex items-center justify-between">
                <span
                  style={{ color: COLORS.ardoise, textDecoration: t.status.done ? "line-through" : "none" }}
                  className="text-sm"
                >
                  {t.label}
                  {rayonAffiche === "__tous__" && t.rayon ? (
                    <span className="opacity-50 text-xs"> · {t.rayon}</span>
                  ) : null}
                </span>
                <span
                  style={{ color: t.status.done ? COLORS.vertClair : COLORS.moutarde }}
                  className="text-xs font-medium shrink-0 ml-2"
                >
                  {t.status.done ? "Fait" : "À faire"}
                </span>
              </div>
            </Etiquette>
          ))
        )}
        <button onClick={() => setTab("taches")} style={{ color: COLORS.vert }} className="text-xs font-medium">
          Voir dans Tâches →
        </button>
      </div>

      {mode === "reassort" && <QuickProductScan products={products} tasks={tasks} saveTasks={saveTasks} />}
      {mode === "reassort" && <QuickProductEdit me={me} products={products} saveProducts={saveProducts} tasks={tasks} saveTasks={saveTasks} />}
      {mode === "reassort" && (me.role === "Chef" || me.role === "Second") && (
        <QuickTGScan me={me} products={products} saveProducts={saveProducts} tasks={tasks} saveTasks={saveTasks} />
      )}

      {planOuvert && (
        <FloatingPlanWindow
          tasks={tasks}
          taskStatuses={taskStatuses}
          setTab={(t) => {
            setPlanOuvert(false);
            onClose();
            setTab(t);
          }}
          products={products}
          promos={promos}
          planGrid={planGrid}
          onClose={() => setPlanOuvert(false)}
        />
      )}

      {confirmQuitter && (
        <div
          className="fixed inset-0 flex items-center justify-center p-4"
          style={{ background: "rgba(38,36,33,0.65)", zIndex: 70 }}
          onClick={() => setConfirmQuitter(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 360 }}
            className="w-full p-6 shadow-2xl text-center"
          >
            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-2">
              Quitter le mode {infosMode.label} ?
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-sm opacity-70 mb-5">
              Es-tu sûr de vouloir quitter ce mode ?
            </div>
            <div className="flex gap-2">
              <button
                onClick={() => setConfirmQuitter(false)}
                style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
                className="flex-1 rounded-lg py-2.5 text-sm font-medium"
              >
                Non, rester
              </button>
              <button
                onClick={() => {
                  setConfirmQuitter(false);
                  onClose();
                }}
                style={{ background: infosMode.color }}
                className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium"
              >
                Oui, quitter
              </button>
            </div>
          </div>
        </div>
      )}

      {rayonOuvert && (
        <RayonDetailScreen
          rayon={rayonOuvert}
          products={products}
          promos={promos}
          tasks={tasks}
          taskStatuses={taskStatuses}
          setTab={setTab}
          onClose={() => setRayonOuvert(null)}
        />
      )}
    </div>
  );
}

function AccueilTab({ me, shifts, tasks, taskStatuses, promos, announcements, products, wines, reappro, planGrid, saveProducts, saveTasks, inventaires, saveInventaires, onEnterInventoryMode, setTab, onQuickAddTask, onOpenReappro, onOpenQuickAdd, onOpenRepertoire, onOpenReception, saveEmployeeMode, saveTaskStatuses, standData, saveStandData }) {
  const [modeOuvert, setModeOuvertRaw] = useState(() => {
    try {
      return sessionStorage.getItem("modeOuvert") || null;
    } catch (e) {
      return null;
    }
  });
  const setModeOuvert = (m) => {
    setModeOuvertRaw(m);
    try {
      if (m) sessionStorage.setItem("modeOuvert", m);
      else sessionStorage.removeItem("modeOuvert");
    } catch (e) {}
  };
  const [modeActif, setModeActif] = useState(() => {
    try {
      return sessionStorage.getItem("modeOuvert") || null;
    } catch (e) {
      return null;
    }
  });
  const [fabOpen, setFabOpen] = useState(false);
  const [search, setSearch] = useState("");

  const today = todayKey();
  const jourAujourdhui = todayJour();
  const monday = getWeekStart(0);
  const weekKey = monday.toISOString().slice(0, 10);

  const mesCreneaux = shifts.filter(
    (s) => s.weekStart === weekKey && s.day === jourAujourdhui && s.employeeName === me.name
  );

  const tachesAujourdhui = tasks
    .filter((t) => (me.rayon === "Général" || t.rayon === me.rayon) && isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }));
  const tachesFaites = tachesAujourdhui.filter((t) => t.status.done).length;
  const efficacite = tachesAujourdhui.length > 0 ? Math.round((tachesFaites / tachesAujourdhui.length) * 100) : null;
  const couleurEfficacite = (pct) => {
    if (pct < 15) return "#C1291E"; // rouge
    if (pct < 50) return "#EA580C"; // orange
    if (pct < 75) return "#FFB400"; // jaune
    return "#16A34A"; // vert
  };

  const promosBientot = promos
    .map((p) => ({ ...p, status: promoStatus(p, today) }))
    .filter((p) => p.status === "En cours" && joursRestants(p.dateFin, today) <= 2);

  const dlcAVerifier = products.filter((p) => p.dlc && joursRestants(p.dlc, today) <= 3);

  const dernieresAnnonces = [...announcements].sort((a, b) => new Date(b.date) - new Date(a.date)).slice(0, 3);

  const weekAgo = (() => {
    const d = new Date(today);
    d.setDate(d.getDate() - 6);
    return d.toISOString().slice(0, 10);
  })();
  const tachesFaitesSemaine = taskStatuses.filter((s) => s.done && s.date >= weekAgo && s.date <= today).length;

  const q = search.trim().toLowerCase();
  const showSearch = q.length > 0;
  const resultsProduits = showSearch
    ? products.filter((p) => produitCorrespond(p, q))
    : [];
  const resultsVins = showSearch
    ? wines.filter(
        (w) => w.nom.toLowerCase().includes(q) || w.origine.toLowerCase().includes(q) || w.cepage.toLowerCase().includes(q)
      )
    : [];
  const resultsAnnonces = showSearch ? announcements.filter((a) => a.text.toLowerCase().includes(q)) : [];

  return (
    <div>
      <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-2xl font-bold mb-1">
        Salut {me.name} 👋
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-sm opacity-60 mb-4">
        {new Date().toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long" })}
      </div>

      <div className="relative mb-5">
        <Search size={14} style={{ position: "absolute", left: 10, top: 10 }} color={COLORS.ardoise} className="opacity-40" />
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Rechercher un produit, un vin, une annonce…"
          style={{ borderColor: "#EBEBEB" }}
          className="w-full border rounded-xl pl-8 pr-3 py-2.5 text-sm outline-none"
        />
      </div>

      {showSearch ? (
        <div>
          {resultsProduits.length === 0 && resultsVins.length === 0 && resultsAnnonces.length === 0 && (
            <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
              Aucun résultat
            </div>
          )}
          {resultsProduits.length > 0 && (
            <div className="mb-4">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5">
                Produits
              </div>
              {resultsProduits.slice(0, 5).map((p) => (
                <Etiquette key={p.id} accent={COLORS.vert} className="mb-2 p-3">
                  <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                    {p.nom}
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    {getProductRayons(p).join(", ")} {p.reference && `· ${p.reference}`}
                  </div>
                </Etiquette>
              ))}
              <button onClick={() => setTab("produits")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Voir dans Produits →
              </button>
            </div>
          )}
          {resultsVins.length > 0 && (
            <div className="mb-4">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5">
                MyCave
              </div>
              {resultsVins.slice(0, 5).map((w) => (
                <Etiquette key={w.id} accent={COLORS.vertClair} className="mb-2 p-3">
                  <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                    {w.nom}
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    {w.couleur} {w.origine && `· ${w.origine}`}
                  </div>
                </Etiquette>
              ))}
              <button onClick={() => setTab("cave")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Voir dans MyCave →
              </button>
            </div>
          )}
          {resultsAnnonces.length > 0 && (
            <div className="mb-4">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5">
                Annonces
              </div>
              {resultsAnnonces.slice(0, 5).map((a) => (
                <Etiquette key={a.id} accent={COLORS.moutarde} className="mb-2 p-3">
                  <div style={{ color: COLORS.ardoise, fontWeight: a.important ? 700 : 400 }} className="text-sm">
                    {a.text}
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mt-0.5">
                    {a.author}
                  </div>
                </Etiquette>
              ))}
              <button onClick={() => setTab("annonces")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Voir dans Annonces →
              </button>
            </div>
          )}
        </div>
      ) : (
        <>
          <div className="grid grid-cols-2 gap-3 mb-5">
            <Etiquette accent={COLORS.vert} className="p-4">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Aujourd'hui
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-2xl font-bold">
                {mesCreneaux.length === 0 ? "Repos" : mesCreneaux.map((s) => `${s.start}–${s.end}`).join(", ")}
              </div>
              <button onClick={() => setTab("planning")} style={{ color: COLORS.vert }} className="text-xs font-medium mt-1">
                Voir le planning →
              </button>
            </Etiquette>
            <Etiquette accent={COLORS.vertClair} className="p-4">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                {me.rayon === "Général" ? "Tâches de l'épicerie" : "Tâches du rayon"}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-2xl font-bold">
                {tachesFaites}/{tachesAujourdhui.length}
              </div>
              <button onClick={() => setTab("taches")} style={{ color: COLORS.vert }} className="text-xs font-medium mt-1">
                Voir les tâches →
              </button>
            </Etiquette>
          </div>

          {efficacite !== null && (
            <Etiquette accent={couleurEfficacite(efficacite)} className="p-4 mb-5">
              <div className="flex items-center justify-between">
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                    Efficacité du jour
                  </div>
                  <div style={{ color: couleurEfficacite(efficacite) }} className="text-3xl font-bold">
                    {efficacite}%
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mt-0.5">
                    {tachesFaites}/{tachesAujourdhui.length} tâche{tachesAujourdhui.length > 1 ? "s" : ""} faite
                    {tachesFaites > 1 ? "s" : ""} aujourd'hui
                  </div>
                </div>
                <div
                  style={{ background: `${couleurEfficacite(efficacite)}18` }}
                  className="w-14 h-14 rounded-full flex items-center justify-center shrink-0"
                >
                  <TrendingUp size={22} color={couleurEfficacite(efficacite)} />
                </div>
              </div>
            </Etiquette>
          )}

          {me.rayon === "Stand" && (
            <button
              onClick={() => {
                if (saveEmployeeMode) saveEmployeeMode("stand");
                setModeActif("stand");
                setModeOuvert("stand");
              }}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-xl py-3.5 mb-5 text-sm font-semibold flex items-center justify-center gap-2"
            >
              <MapPin size={18} /> Ouvrir le mode Stand
            </button>
          )}

          {me.rayon !== "Stand" && (
            <div className="mb-5">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
                Mon mode du jour
              </div>
              <div className="grid grid-cols-2 gap-2">
                {[
                  { id: "livraison", label: "Livraison", icon: Package, color: COLORS.moutarde },
                  { id: "reassort", label: "Réassort", icon: ShoppingBasket, color: COLORS.vertClair },
                  { id: "stand", label: "Stand", icon: MapPin, color: COLORS.vert },
                  { id: "dimanche", label: "Dimanche / Panic", icon: AlertTriangle, color: COLORS.tomate },
                ].map((m) => (
                  <button
                    key={m.id}
                    onClick={() => {
                      if (saveEmployeeMode) saveEmployeeMode(m.id);
                      setModeActif(m.id);
                      setModeOuvert(m.id);
                    }}
                    style={{
                      background: modeActif === m.id ? m.color : COLORS.card,
                      color: modeActif === m.id ? "#fff" : COLORS.ardoise,
                      border: modeActif === m.id ? "none" : "1px solid #EBEBEB",
                    }}
                    className="rounded-xl p-3 flex flex-col items-center justify-center gap-1"
                  >
                    <m.icon size={18} />
                    <span className="text-xs font-medium">{m.label}</span>
                  </button>
                ))}
              </div>
            </div>
          )}

          <Etiquette accent={COLORS.moutarde} className="p-4 mb-5">
            <div className="flex items-center gap-2">
              <TrendingUp size={16} color={COLORS.vert} />
              <div style={{ color: COLORS.ardoise }} className="text-sm">
                <span className="font-semibold">{tachesFaitesSemaine}</span> tâche{tachesFaitesSemaine > 1 ? "s" : ""} faite
                {tachesFaitesSemaine > 1 ? "s" : ""} par l'équipe cette semaine
              </div>
            </div>
          </Etiquette>

          {dlcAVerifier.length > 0 && (
            <div className="mb-5">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5 flex items-center gap-1">
                <AlertTriangle size={12} /> DLC à vérifier
              </div>
              {dlcAVerifier.map((p) => {
                const j = joursRestants(p.dlc, today);
                return (
                  <Etiquette key={p.id} accent={COLORS.tomate} className="mb-2 p-3">
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                      {p.nom}
                    </div>
                    <div style={{ color: COLORS.tomate }} className="text-xs font-medium">
                      {j < 0 ? "DLC dépassée" : j === 0 ? "DLC aujourd'hui" : `DLC dans ${j} jour${j > 1 ? "s" : ""}`}
                    </div>
                  </Etiquette>
                );
              })}
              <button onClick={() => setTab("taches")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Une tâche de vérification a été créée →
              </button>
            </div>
          )}

          {promosBientot.length > 0 && (
            <div className="mb-5">
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5 flex items-center gap-1">
                <Bell size={12} /> Promos qui se terminent bientôt
              </div>
              {promosBientot.map((p) => {
                const j = joursRestants(p.dateFin, today);
                return (
                  <Etiquette key={p.id} accent={COLORS.tomate} className="mb-2 p-3">
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                      {p.nom}
                    </div>
                    <div style={{ color: COLORS.tomate }} className="text-xs font-medium">
                      {j <= 0 ? "Se termine aujourd'hui" : `Finit dans ${j} jour${j > 1 ? "s" : ""}`}
                    </div>
                  </Etiquette>
                );
              })}
              <button onClick={() => setTab("promos")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Voir toutes les promos →
              </button>
            </div>
          )}

          <div>
            <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-1.5">
              Dernières annonces
            </div>
            {dernieresAnnonces.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
                Aucune annonce pour l'instant
              </div>
            )}
            {dernieresAnnonces.map((a) => (
              <Etiquette key={a.id} accent={a.important ? COLORS.tomate : COLORS.vertClair} className="mb-2 p-3">
                <div style={{ color: COLORS.ardoise, fontWeight: a.important ? 700 : 400 }} className="text-sm">
                  {a.text}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mt-0.5">
                  {a.author}
                </div>
              </Etiquette>
            ))}
            {announcements.length > 0 && (
              <button onClick={() => setTab("annonces")} style={{ color: COLORS.vert }} className="text-xs font-medium">
                Voir toutes les annonces →
              </button>
            )}
          </div>
        </>
      )}

      {fabOpen && (
        <div className="fixed inset-0 z-20" onClick={() => setFabOpen(false)} />
      )}

      {[
        { id: "produits", label: "Produits", icon: Package, dx: -80, dy: 0, action: () => setTab("produits") },
        { id: "taches", label: "Tâches", icon: CheckSquare, dx: -69, dy: -40, action: onQuickAddTask },
        { id: "reappro", label: "Réappro", icon: ShoppingBasket, dx: -40, dy: -69, action: onOpenReappro },
        { id: "promos", label: "Promos", icon: Percent, dx: 0, dy: -80, action: () => setTab("promos") },
      ].map((b) => (
        <button
          key={b.id}
          onClick={() => {
            b.action();
            setFabOpen(false);
          }}
          aria-label={b.label}
          style={{
            background: COLORS.card,
            color: COLORS.vert,
            border: `1px solid #EBEBEB`,
            right: 20 - b.dx,
            bottom: 96 - b.dy,
            opacity: fabOpen ? 1 : 0,
            transform: fabOpen ? "scale(1)" : "scale(0.4)",
            pointerEvents: fabOpen ? "auto" : "none",
            transition: "opacity 0.18s ease, transform 0.18s ease",
            boxShadow: "0 4px 14px rgba(0,0,0,0.18)",
          }}
          className="fixed z-30 w-12 h-12 rounded-full flex items-center justify-center"
        >
          <b.icon size={20} />
        </button>
      ))}

      <button
        onClick={() => setFabOpen(!fabOpen)}
        style={{
          background: COLORS.vert,
          boxShadow: "0 4px 14px rgba(255,56,92,0.4)",
          transform: fabOpen ? "rotate(45deg)" : "rotate(0deg)",
          transition: "transform 0.18s ease",
        }}
        className="fixed bottom-24 right-5 z-30 w-14 h-14 rounded-full flex items-center justify-center text-white"
        aria-label={fabOpen ? "Fermer le menu rapide" : "Ouvrir le menu rapide"}
      >
        <Plus size={26} />
      </button>

      <InventaireAssignePopup
        me={me}
        inventaires={inventaires}
        saveInventaires={saveInventaires}
        onEnterInventoryMode={onEnterInventoryMode}
      />

      {modeOuvert === "dimanche" && (
        <SundayModeScreen
          me={me}
          tasks={tasks}
          saveTasks={saveTasks}
          taskStatuses={taskStatuses}
          saveTaskStatuses={saveTaskStatuses}
          products={products}
          onClose={() => setModeOuvert(null)}
        />
      )}

      {modeOuvert === "stand" && (
        <StandModeScreen
          me={me}
          tasks={tasks}
          saveTasks={saveTasks}
          taskStatuses={taskStatuses}
          saveTaskStatuses={saveTaskStatuses}
          products={products}
          saveProducts={saveProducts}
          standData={standData}
          saveStandData={saveStandData}
          onClose={() => setModeOuvert(null)}
        />
      )}

      {modeOuvert && modeOuvert !== "dimanche" && modeOuvert !== "stand" && (
        <ModeHubScreen
          mode={modeOuvert}
          me={me}
          tasks={tasks}
          taskStatuses={taskStatuses}
          products={products}
          promos={promos}
          reappro={reappro}
          planGrid={planGrid}
          saveProducts={saveProducts}
          saveTasks={saveTasks}
          inventaires={inventaires}
          saveInventaires={saveInventaires}
          onEnterInventoryMode={onEnterInventoryMode}
          setTab={setTab}
          onOpenReappro={onOpenReappro}
          onOpenQuickAdd={onOpenQuickAdd}
          onOpenRepertoire={onOpenRepertoire}
          onOpenReception={onOpenReception}
          onClose={() => setModeOuvert(null)}
        />
      )}
    </div>
  );
}

function icsEscape(t) {
  return String(t || "").replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n");
}

function downloadPlanningICS(shifts, nomEmploye, tous = false) {
  const pad = (n) => String(n).padStart(2, "0");
  const fmtLocal = (d, hhmm) => {
    const [h, m] = (hhmm || "00:00").split(":");
    return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}T${pad(h)}${pad(m)}00`;
  };
  const debutAujourdhui = new Date();
  debutAujourdhui.setHours(0, 0, 0, 0);

  const evenements = [];
  shifts
    .filter((sh) => (tous || sh.employeeName === nomEmploye) && sh.weekStart)
    .forEach((sh) => {
      const base = new Date(`${sh.weekStart}T12:00:00`);
      while (base.getDay() !== 1) base.setDate(base.getDate() + 1); // lundi de la semaine
      const idx = JOURS.indexOf(sh.day);
      if (idx < 0) return;
      const jour = new Date(base);
      jour.setDate(base.getDate() + idx);
      if (jour < debutAujourdhui) return;
      const fin = new Date(jour);
      if ((sh.end || "") <= (sh.start || "")) fin.setDate(fin.getDate() + 1);
      evenements.push(
        [
          "BEGIN:VEVENT",
          `UID:${sh.id || uid()}@myepicerie`,
          `DTSTAMP:${new Date().toISOString().replace(/[-:]/g, "").slice(0, 15)}Z`,
          `DTSTART:${fmtLocal(jour, sh.start)}`,
          `DTEND:${fmtLocal(fin, sh.end)}`,
          `SUMMARY:${icsEscape(tous ? `Travail — ${sh.employeeName}` : "Travail — épicerie Grand Frais")}`,
          "END:VEVENT",
        ].join("\r\n")
      );
    });

  if (evenements.length === 0) {
    alert("Aucun créneau à venir à exporter.");
    return;
  }
  const contenu = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//MyEpicerie//Planning//FR", "CALSCALE:GREGORIAN", ...evenements, "END:VCALENDAR"].join("\r\n");
  const blob = new Blob([contenu], { type: "text/calendar;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "mon-planning.ics";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

function PlanningTab({ me, shifts, saveShifts, employees, weekOffset, setWeekOffset, requests, saveRequests, conges, saveConges, view, setView, setTab }) {
  const canManage = me.role === "Chef" || me.role === "Second";
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ employeeName: me.name, day: JOURS[0], start: "08:00", end: "16:00" });
  const [rayonFilterPlanning, setRayonFilterPlanning] = useState("Tous");
  const [employeeFilterPlanning, setEmployeeFilterPlanning] = useState("Tous");
  const [sortAlpha, setSortAlpha] = useState(false);
  const monday = getWeekStart(weekOffset);
  const weekDates = JOURS.map((_, i) => {
    const d = new Date(monday);
    d.setDate(monday.getDate() + i);
    return d;
  });
  const weekLabel = `${fmtDate(weekDates[0])} – ${fmtDate(weekDates[6])}`;

  const addShift = async () => {
    const next = [...shifts, { id: uid(), weekStart: monday.toISOString().slice(0, 10), ...form }];
    await saveShifts(next);
    setShowForm(false);
  };
  const removeShift = async (id) => {
    await saveShifts(shifts.filter((s) => s.id !== id));
  };

  const weekKey = monday.toISOString().slice(0, 10);
  const weekShiftsRaw = shifts.filter((s) => s.weekStart === weekKey);
  const weekShifts = weekShiftsRaw.filter((s) => {
    if (employeeFilterPlanning !== "Tous" && s.employeeName !== employeeFilterPlanning) return false;
    if (rayonFilterPlanning !== "Tous") {
      const emp = employees.find((e) => e.name === s.employeeName);
      if (!emp || emp.rayon !== rayonFilterPlanning) return false;
    }
    return true;
  });

  // Les exports ne contiennent que le planning de la personne connectée, sauf pour le chef (tout le monde).
  const exportShifts = me.role === "Chef" ? weekShifts : weekShiftsRaw.filter((s) => s.employeeName === me.name);

  const exportPlanningPDF = () => {
    const rows = JOURS.map((jour, i) => {
      const dayShifts = exportShifts.filter((s) => s.day === jour);
      const lignes = dayShifts.length
        ? dayShifts.map((s) => `${s.employeeName} (${s.start}–${s.end})`).join("<br/>")
        : "—";
      return `<tr><td>${jour} ${fmtDate(weekDates[i])}</td><td>${lignes}</td></tr>`;
    }).join("");
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Planning ${weekLabel}</title>
      <style>
        body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#222;}
        h1{font-size:20px;margin:0 0 16px;}
        table{width:100%;border-collapse:collapse;font-size:13px;}
        th,td{border-bottom:1px solid #ddd;padding:8px;text-align:left;vertical-align:top;}
        th{background:#f7f7f7;}
        .printBtn{background:#FF385C;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:16px;}
        @media print { .printBtn { display:none; } }
      </style>
      </head><body>
        <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
        <h1>MyÉpicerie — Planning semaine du ${weekLabel}</h1>
        <table><thead><tr><th>Jour</th><th>Créneaux</th></tr></thead><tbody>${rows}</tbody></table>
      </body></html>`;
    const win = window.open("", "_blank");
    if (!win) {
      alert("La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page, puis réessaie.");
      return;
    }
    win.document.open();
    win.document.write(html);
    win.document.close();
    win.focus();
    if (setTab) setTab("accueil");
  };

  const exportPlanningExcel = () => {
    const data = [];
    JOURS.forEach((jour, i) => {
      const dayShifts = exportShifts.filter((s) => s.day === jour);
      if (dayShifts.length === 0) {
        data.push({ Jour: `${jour} ${fmtDate(weekDates[i])}`, Employé: "", Début: "", Fin: "" });
      } else {
        dayShifts.forEach((s) => {
          data.push({ Jour: `${jour} ${fmtDate(weekDates[i])}`, Employé: s.employeeName, Début: s.start, Fin: s.end });
        });
      }
    });
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Planning");
    XLSX.writeFile(wb, `planning-semaine-du-${weekKey}.xlsx`);
  };

  return (
    <div>
      <div className="flex gap-2 mb-4">
        <button
          onClick={() => setView("planning")}
          style={{
            background: view === "planning" ? COLORS.vert : "transparent",
            color: view === "planning" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Calendar size={13} /> Planning
        </button>
        <button
          onClick={() => setView("conges")}
          style={{
            background: view === "conges" ? COLORS.vert : "transparent",
            color: view === "conges" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <CalendarDays size={13} /> Congés
        </button>
      </div>

      {view === "conges" && (
        <CongesTab me={me} employees={employees} shifts={shifts} conges={conges} saveConges={saveConges} />
      )}

      {view === "planning" && (
        <>
      {!canManage && (
        <div style={{ color: COLORS.ardoise, background: `${COLORS.moutarde}22` }} className="text-xs rounded-lg px-3 py-2 mb-3">
          Seuls le chef et le second peuvent modifier le planning. Utilise le formulaire en bas de page pour une demande.
        </div>
      )}
      <div className="flex items-center justify-between mb-4">
        <button onClick={() => setWeekOffset(weekOffset - 1)} style={{ color: COLORS.vert }}>
          <ChevronLeft />
        </button>
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg">
          Semaine du {weekLabel}
        </div>
        <button onClick={() => setWeekOffset(weekOffset + 1)} style={{ color: COLORS.vert }}>
          <ChevronRight />
        </button>
      </div>

      <div className="flex gap-2 mb-4">
        <button
          onClick={exportPlanningPDF}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Printer size={12} /> PDF
        </button>
        <button
          onClick={() => downloadPlanningICS(shifts, me.name, me.role === "Chef")}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <CalendarDays size={12} /> Agenda
        </button>
        <button
          onClick={exportPlanningExcel}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <FileSpreadsheet size={12} /> Excel
        </button>
      </div>

      <div className="flex gap-2 mb-2">
        <select
          value={rayonFilterPlanning}
          onChange={(e) => setRayonFilterPlanning(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
        >
          <option value="Tous">Tous les rayons</option>
          {RAYONS.map((r) => (
            <option key={r} value={r}>
              {r}
            </option>
          ))}
        </select>
        <select
          value={employeeFilterPlanning}
          onChange={(e) => setEmployeeFilterPlanning(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
        >
          <option value="Tous">Toute l'équipe</option>
          {[...employees].sort((a, b) => a.name.localeCompare(b.name)).map((e) => (
            <option key={e.id} value={e.name}>
              {e.name}
            </option>
          ))}
        </select>
      </div>

      <button
        onClick={() => setSortAlpha(!sortAlpha)}
        style={{
          background: sortAlpha ? COLORS.vert : "transparent",
          color: sortAlpha ? "#fff" : COLORS.ardoise,
          borderColor: `${COLORS.vert}55`,
        }}
        className="border rounded-full px-3 py-1 text-xs font-medium mb-4 flex items-center gap-1 w-fit"
      >
        <ArrowLeftRight size={12} style={{ transform: "rotate(90deg)" }} /> Trier A → Z
      </button>

      {JOURS.map((jour, i) => {
        const dayShifts = weekShifts
          .filter((s) => s.day === jour)
          .sort((a, b) => (sortAlpha ? a.employeeName.localeCompare(b.employeeName) : 0));
        return (
          <div key={jour} className="mb-3">
            <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-60 mb-1">
              {jour} {fmtDate(weekDates[i])}
            </div>
            {dayShifts.length === 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic py-1">
                Personne de prévu
              </div>
            )}
            {dayShifts.map((s) => (
              <Etiquette
                key={s.id}
                accent={s.employeeName === me.name ? COLORS.moutarde : COLORS.vertClair}
                className="mb-1.5 p-3 flex items-center justify-between"
              >
                <div>
                  <div style={{ color: COLORS.ardoise }} className="font-medium text-sm">
                    {s.employeeName}
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    {s.start} – {s.end}
                  </div>
                </div>
                {canManage && (
                  <button onClick={() => removeShift(s.id)} className="opacity-40 hover:opacity-100">
                    <Trash2 size={15} color={COLORS.tomate} />
                  </button>
                )}
              </Etiquette>
            ))}
          </div>
        );
      })}

      {canManage && (
        <>
          {!showForm ? (
            <button
              onClick={() => setShowForm(true)}
              style={{ borderColor: COLORS.vert, color: COLORS.vert }}
              className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mt-2"
            >
              <Plus size={16} /> Ajouter un créneau
            </button>
          ) : (
            <div style={{ background: COLORS.card }} className="rounded-xl p-4 mt-2 shadow">
              <div className="flex justify-between items-center mb-3">
                <div style={{ color: COLORS.vert }} className="font-medium text-sm">
                  Nouveau créneau
                </div>
                <button onClick={() => setShowForm(false)}>
                  <X size={16} />
                </button>
              </div>
              <select
                value={form.employeeName}
                onChange={(e) => setForm({ ...form, employeeName: e.target.value })}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
              >
                <option value={me.name}>{me.name} (moi)</option>
                {employees.filter((e) => e.name !== me.name && estVisible(e)).map((e) => (
                  <option key={e.id} value={e.name}>
                    {e.name}
                  </option>
                ))}
              </select>
              <select
                value={form.day}
                onChange={(e) => setForm({ ...form, day: e.target.value })}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
              >
                {JOURS.map((j) => (
                  <option key={j} value={j}>
                    {j}
                  </option>
                ))}
              </select>
              <div className="flex gap-2 mb-3">
                <input
                  type="time"
                  value={form.start}
                  onChange={(e) => setForm({ ...form, start: e.target.value })}
                  className="flex-1 border rounded-lg px-3 py-2 text-sm"
                />
                <input
                  type="time"
                  value={form.end}
                  onChange={(e) => setForm({ ...form, end: e.target.value })}
                  className="flex-1 border rounded-lg px-3 py-2 text-sm"
                />
              </div>
              <button
                onClick={addShift}
                style={{ background: COLORS.vert }}
                className="w-full text-white rounded-lg py-2 text-sm font-medium"
              >
                Ajouter
              </button>
            </div>
          )}
        </>
      )}

      <RequestsSection me={me} requests={requests} saveRequests={saveRequests} canManage={canManage} />
        </>
      )}
    </div>
  );
}

const REQUEST_TYPES = ["Changement d'horaire", "Indisponibilité"];

function RequestsSection({ me, requests, saveRequests, canManage }) {
  const [type, setType] = useState(REQUEST_TYPES[0]);
  const [day, setDay] = useState(JOURS[0]);
  const [message, setMessage] = useState("");

  const submit = async () => {
    if (!message.trim()) return;
    const next = [
      {
        id: uid(),
        employeeName: me.name,
        rayon: me.rayon,
        type,
        day,
        message: message.trim(),
        date: new Date().toISOString(),
        status: "En attente",
      },
      ...requests,
    ];
    await saveRequests(next);
    setMessage("");
  };

  const setStatus = async (id, status) => {
    const next = requests.map((r) => (r.id === id ? { ...r, status } : r));
    await saveRequests(next);
  };
  const remove = async (id) => {
    await saveRequests(requests.filter((r) => r.id !== id));
  };

  const visible = canManage ? requests : requests.filter((r) => r.employeeName === me.name);
  const sorted = [...visible].sort((a, b) => new Date(b.date) - new Date(a.date));

  return (
    <div className="mt-8">
      <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-lg mb-3">
        {canManage ? "Demandes de l'équipe" : "Mes demandes"}
      </div>

      {!canManage && (
        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mb-4 shadow-sm">
          <div className="flex gap-2 mb-2">
            <select
              value={type}
              onChange={(e) => setType(e.target.value)}
              className="flex-1 border rounded-lg px-3 py-2 text-sm"
            >
              {REQUEST_TYPES.map((t) => (
                <option key={t} value={t}>
                  {t}
                </option>
              ))}
            </select>
            <select
              value={day}
              onChange={(e) => setDay(e.target.value)}
              className="flex-1 border rounded-lg px-3 py-2 text-sm"
            >
              {JOURS.map((j) => (
                <option key={j} value={j}>
                  {j}
                </option>
              ))}
            </select>
          </div>
          <textarea
            value={message}
            onChange={(e) => setMessage(e.target.value)}
            placeholder="Précise ta demande (ex: échange de créneau avec quelqu'un, absence prévue…)"
            rows={2}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none resize-none mb-2"
          />
          <button onClick={submit} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Envoyer la demande
          </button>
        </div>
      )}

      {sorted.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune demande
        </div>
      )}

      {sorted.map((r) => (
        <Etiquette
          key={r.id}
          accent={r.status === "Traité" ? COLORS.vertClair : COLORS.moutarde}
          className="mb-2 p-3"
        >
          <div className="flex items-start justify-between mb-1">
            <div>
              <span style={{ color: COLORS.vert }} className="text-sm font-semibold">
                {r.type}
              </span>
              <span style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
                {" "}
                · {r.day}
              </span>
            </div>
            <span
              style={{ color: r.status === "Traité" ? COLORS.vertClair : COLORS.tomate }}
              className="text-xs font-medium shrink-0"
            >
              {r.status}
            </span>
          </div>
          {canManage && (
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              {r.employeeName} · {r.rayon}
            </div>
          )}
          <div style={{ color: COLORS.ardoise }} className="text-sm mb-2">
            {r.message}
          </div>
          {canManage && (
            <div className="flex gap-2">
              {r.status !== "Traité" && (
                <button
                  onClick={() => setStatus(r.id, "Traité")}
                  style={{ color: COLORS.vert }}
                  className="text-xs font-medium flex items-center gap-1"
                >
                  <Check size={12} /> Marquer traité
                </button>
              )}
              <button onClick={() => remove(r.id)} style={{ color: COLORS.tomate }} className="text-xs font-medium flex items-center gap-1">
                <Trash2 size={12} /> Supprimer
              </button>
            </div>
          )}
        </Etiquette>
      ))}
    </div>
  );
}

function todayJour() {
  const idx = (new Date().getDay() + 6) % 7; // 0 = Lundi ... 6 = Dimanche
  return JOURS[idx];
}

function dayOfWeekFromDateStr(dateStr) {
  const idx = (new Date(dateStr + "T00:00:00").getDay() + 6) % 7;
  return JOURS[idx];
}

function isTaskActiveToday(task, today, jourAujourdhui) {
  if (task.type === "periodique") {
    if (task.frequency === "quotidien") return true;
    if (task.frequency === "hebdomadaire") return (task.daysOfWeek || []).includes(jourAujourdhui);
    return false;
  }
  // occasionnelle
  return task.date === today;
}

function getTaskStatus(task, taskStatuses, today) {
  const found = taskStatuses.find((s) => s.taskId === task.id && s.date === today);
  if (found) return found;
  // compat avec les anciennes tâches (avant prise/périodicité)
  if (task.done !== undefined) {
    return { taskId: task.id, date: today, claimedBy: task.doneBy || null, done: !!task.done, doneBy: task.doneBy || null };
  }
  return { taskId: task.id, date: today, claimedBy: null, done: false, doneBy: null };
}

function produitDeTache(t, products) {
  const id = t.etiquetteProduitId || t.ddmProduitId || t.produitId;
  if (id) {
    const p = products.find((x) => x.id === id);
    if (p) return p;
  }
  // anciennes tâches : on retrouve le produit par le nom écrit dans le libellé
  const m = /^(?:Imprimer étiquette|Compléter la fiche|Contrôle DDM)\s*:\s*(.+?)(?:\s*\([^()]*\))?$/.exec(t.label || "");
  if (!m) return null;
  const nom = m[1].trim().toLowerCase();
  return products.find((x) => (x.nom || "").trim().toLowerCase() === nom) || null;
}

function FicheProduitPopup({ produit, onClose }) {
  const ligne = (label, val) =>
    val ? (
      <div className="mb-2">
        <div style={{ color: COLORS.ardoise }} className="text-[11px] uppercase tracking-wide opacity-50">
          {label}
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm">
          {val}
        </div>
      </div>
    ) : null;
  const ddms = datesDdmProduit(produit)
    .map((d) => `${d.date.split("-").reverse().join("/")}${d.qte ? ` (x${d.qte})` : ""}`)
    .join(" · ");
  return (
    <div className="fixed inset-0 z-[70] flex items-center justify-center p-5" style={{ background: "rgba(38,36,33,0.55)" }} onClick={onClose}>
      <div
        style={{ background: COLORS.card }}
        className="w-full max-w-sm max-h-[85vh] overflow-y-auto rounded-2xl p-5 shadow-xl"
        onClick={(e) => e.stopPropagation()}
      >
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-3">
          {produit.nom}
        </div>
        {produit.antivol && (
          <div style={{ background: COLORS.tomate, color: "#fff" }} className="rounded-lg p-3 mb-3 text-sm font-bold flex items-center gap-2">
            <Lock size={16} className="shrink-0" /> ANTIVOL — {ANTIVOL_MESSAGE}
          </div>
        )}
        {produit.alerte && produit.alerte.active && produit.alerte.message && (
          <div style={{ background: `${COLORS.tomate}18`, color: COLORS.tomate }} className="rounded-lg p-3 mb-3 text-sm flex items-start gap-2">
            <AlertTriangle size={16} className="shrink-0 mt-0.5" />
            <div>{produit.alerte.message}</div>
          </div>
        )}
        {ligne("Rayon", getProductRayons(produit).join(", "))}
        {ligne("Référence", produit.reference)}
        {ligne("Origine", produit.origine)}
        {ligne("Allergènes", produit.allergenes)}
        {ligne("DDM / DLC", ddms)}
        {ligne("Description", produit.description)}
        <button onClick={onClose} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium mt-3">
          Fermer
        </button>
      </div>
    </div>
  );
}

function TachesTab({ me, tasks, saveTasks, taskStatuses, saveTaskStatuses, employees, autoOpenForm, onAutoOpenHandled, rayonGroups, inventaires, saveInventaires, onEnterInventoryMode, products }) {
  const [ficheProduit, setFicheProduit] = useState(null);
  const canManage = me.role === "Chef" || me.role === "Second";
  const [showForm, setShowForm] = useState(false);
  const [label, setLabel] = useState("");
  const [rayonFilter, setRayonFilter] = useState(me.rayon === "Général" ? "Tous" : me.rayon);
  const [taskRayon, setTaskRayon] = useState(me.rayon === "Général" ? RAYONS[0] : me.rayon);
  const [cibleType, setCibleType] = useState("rayon"); // "rayon" | "groupe"
  const [taskGroupId, setTaskGroupId] = useState("");
  const [type, setType] = useState("occasionnelle");
  const [date, setDate] = useState(todayKey());
  const [frequency, setFrequency] = useState("quotidien");
  const [daysOfWeek, setDaysOfWeek] = useState([]);
  const [heure, setHeure] = useState("");
  const [assignedTo, setAssignedTo] = useState([]);

  useEffect(() => {
    if (autoOpenForm) {
      setShowForm(true);
      if (onAutoOpenHandled) onAutoOpenHandled();
    }
  }, [autoOpenForm]);

  const today = todayKey();
  const jourAujourdhui = todayJour();

  const toggleDay = (j) => {
    setDaysOfWeek((prev) => (prev.includes(j) ? prev.filter((d) => d !== j) : [...prev, j]));
  };

  const toggleAssigned = (name) => {
    setAssignedTo((prev) => (prev.includes(name) ? prev.filter((n) => n !== name) : [...prev, name]));
  };

  const addTask = async () => {
    if (!label.trim()) return;
    const effectiveType = canManage ? type : "occasionnelle";
    const cibleRayons =
      cibleType === "groupe" ? (rayonGroups.find((g) => g.id === taskGroupId)?.rayons || []) : [taskRayon];
    if (cibleRayons.length === 0) return;

    const nouvellesTaches = cibleRayons.map((r) => {
      const base = {
        id: uid(),
        rayon: r,
        label: label.trim(),
        type: effectiveType,
        heure: heure || null,
        assignedTo: canManage ? assignedTo : [],
        createdAt: new Date().toISOString(),
      };
      return effectiveType === "occasionnelle"
        ? { ...base, date }
        : { ...base, frequency, daysOfWeek: frequency === "hebdomadaire" ? daysOfWeek : [] };
    });

    await saveTasks([...tasks, ...nouvellesTaches]);
    if (canManage && assignedTo.length > 0) {
      sendPushNotification({
        title: "✓ Nouvelle tâche pour toi",
        body: label.trim(),
        targetNames: assignedTo,
        url: "/",
      });
    }
    setLabel("");
    setHeure("");
    setDaysOfWeek([]);
    setAssignedTo([]);
    setShowForm(false);
  };

  const removeTask = async (id) => {
    await saveTasks(tasks.filter((t) => t.id !== id));
    await saveTaskStatuses(taskStatuses.filter((s) => s.taskId !== id));
  };

  const updateStatus = async (taskId, patch) => {
    const exists = taskStatuses.some((s) => s.taskId === taskId && s.date === today);
    const next = exists
      ? taskStatuses.map((s) => (s.taskId === taskId && s.date === today ? { ...s, ...patch } : s))
      : [...taskStatuses, { taskId, date: today, claimedBy: null, done: false, doneBy: null, ...patch }];
    await saveTaskStatuses(next);
  };

  const claim = (taskId) => updateStatus(taskId, { claimedBy: me.name, claimedAt: new Date().toISOString() });
  const release = (taskId) => updateStatus(taskId, { claimedBy: null, claimedAt: null });
  const toggleDone = (taskId, current) =>
    updateStatus(taskId, { done: !current.done, doneBy: !current.done ? me.name : null });

  const dayTasks = tasks
    .filter((t) => (t.priorite || rayonFilter === "Tous" || t.rayon === rayonFilter) && isTaskActiveToday(t, today, jourAujourdhui))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today) }))
    .sort((a, b) => {
      if (a.status.done !== b.status.done) return a.status.done ? 1 : -1;
      if (!!a.priorite !== !!b.priorite) return a.priorite ? -1 : 1;
      return (a.heure || "99:99").localeCompare(b.heure || "99:99");
    });
  const doneCount = dayTasks.filter((t) => t.status.done).length;

  return (
    <div>
      <InventaireAssigneBanner
        me={me}
        inventaires={inventaires}
        saveInventaires={saveInventaires}
        onEnterInventoryMode={onEnterInventoryMode}
      />
      <select
        value={rayonFilter}
        onChange={(e) => setRayonFilter(e.target.value)}
        style={{ borderColor: `${COLORS.vert}33` }}
        className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
      >
        <option value="Tous">Tous les rayons</option>
        {RAYONS.map((r) => (
          <option key={r} value={r}>
            {r}
          </option>
        ))}
      </select>

      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Aujourd'hui · {doneCount}/{dayTasks.length} fait{doneCount > 1 ? "es" : ""}
      </div>

      {dayTasks.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-3">
          Aucune tâche {rayonFilter === "Tous" ? "" : "pour ce rayon "}aujourd'hui
        </div>
      )}

      {dayTasks.map((t) => {
        const s = t.status;
        const isAssigned = t.assignedTo && t.assignedTo.length > 0;
        const isMine = s.claimedBy === me.name;
        const takenByOther = s.claimedBy && !isMine;
        const canInteract = isAssigned ? canManage || t.assignedTo.includes(me.name) : true;
        const produitLie = !s.done ? produitDeTache(t, products || []) : null;
        const voirFiche = !!produitLie && (isMine || (isAssigned && t.assignedTo.includes(me.name)));
        return (
          <Etiquette
            key={t.id}
            accent={
              s.done
                ? COLORS.vertClair
                : t.priorite
                ? COLORS.tomate
                : isAssigned
                ? COLORS.vert
                : takenByOther
                ? "#9a9186"
                : COLORS.moutarde
            }
            className="mb-2 p-3"
          >
            <div className="flex items-center gap-3">
              <button
                onClick={() => toggleDone(t.id, s)}
                disabled={isAssigned ? !canInteract && !s.done : !isMine && !s.done}
                style={{
                  background: s.done ? COLORS.vert : "transparent",
                  borderColor: s.done ? COLORS.vert : takenByOther && !isAssigned ? "#9a9186" : COLORS.vert,
                  opacity: (isAssigned ? !canInteract && !s.done : !isMine && !s.done) ? 0.4 : 1,
                }}
                className="w-6 h-6 rounded-md border-2 flex items-center justify-center shrink-0"
              >
                {s.done && <Check size={14} color="white" />}
              </button>
              <div className="flex-1">
                <div
                  onClick={voirFiche ? () => setFicheProduit(produitLie) : undefined}
                  style={{ color: COLORS.ardoise, textDecoration: s.done ? "line-through" : "none", cursor: voirFiche ? "pointer" : "default" }}
                  className="text-sm"
                >
                  {t.label}
                </div>
                {voirFiche && (
                  <button
                    onClick={() => setFicheProduit(produitLie)}
                    style={{ color: COLORS.vert }}
                    className="text-xs font-medium underline mt-0.5"
                  >
                    Voir la fiche produit
                  </button>
                )}
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 flex items-center gap-2 flex-wrap mt-0.5">
                  {t.priorite && (
                    <span style={{ color: COLORS.tomate, opacity: 1 }} className="flex items-center gap-1 font-semibold">
                      <AlertTriangle size={11} />
                      Prioritaire
                    </span>
                  )}
                  <span className="flex items-center gap-1">
                    <MapPin size={11} />
                    {t.rayon}
                  </span>
                  {t.type === "periodique" ? (
                    <span className="flex items-center gap-1">
                      <Repeat size={11} />
                      {t.frequency === "quotidien" ? "Tous les jours" : (t.daysOfWeek || []).join(", ") || "Hebdomadaire"}
                    </span>
                  ) : (
                    <span>Ponctuelle</span>
                  )}
                  {t.heure && (
                    <span className="flex items-center gap-1">
                      <Clock size={11} />
                      {t.heure}
                    </span>
                  )}
                </div>
                {s.done ? (
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mt-0.5">
                    fait par {s.doneBy}
                  </div>
                ) : isAssigned ? (
                  <div style={{ color: COLORS.vert }} className="text-xs opacity-80 mt-0.5 flex items-center gap-1">
                    <Users size={11} /> assignée à {t.assignedTo.join(", ")}
                  </div>
                ) : s.claimedBy ? (
                  <div style={{ color: isMine ? COLORS.vert : COLORS.ardoise }} className="text-xs opacity-70 mt-0.5 flex items-center gap-1">
                    <Lock size={11} /> prise par {s.claimedBy}
                  </div>
                ) : null}
              </div>
              <button onClick={() => removeTask(t.id)} className="opacity-30 hover:opacity-100 shrink-0">
                <Trash2 size={14} color={COLORS.tomate} />
              </button>
            </div>

            {!s.done && !isAssigned && (
              <div className="flex gap-2 mt-2 pl-9">
                {!s.claimedBy && (
                  <button
                    onClick={() => claim(t.id)}
                    style={{ color: COLORS.vert }}
                    className="text-xs font-medium flex items-center gap-1"
                  >
                    <Unlock size={12} /> Prendre cette tâche
                  </button>
                )}
                {isMine && (
                  <button
                    onClick={() => release(t.id)}
                    style={{ color: COLORS.ardoise }}
                    className="text-xs font-medium opacity-60"
                  >
                    Libérer
                  </button>
                )}
              </div>
            )}
          </Etiquette>
        );
      })}

      {ficheProduit && <FicheProduitPopup produit={ficheProduit} onClose={() => setFicheProduit(null)} />}

      <button
        onClick={() => setShowForm(true)}
        style={{ borderColor: COLORS.vert, color: COLORS.vert }}
        className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mt-3"
      >
        <Plus size={16} /> Nouvelle tâche
      </button>

      {showForm && (
        <div
          className="fixed inset-0 flex items-center justify-center z-40 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => setShowForm(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440 }}
            className="w-full p-6 max-h-[85vh] overflow-y-auto shadow-2xl"
          >
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              Nouvelle tâche
            </div>
            <button onClick={() => setShowForm(false)}>
              <X size={16} />
            </button>
          </div>

          <input
            value={label}
            onChange={(e) => setLabel(e.target.value)}
            placeholder="Ex: Nettoyer la vitrine…"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Rayon concerné
          </div>

          {rayonGroups.length > 0 && (
            <div className="flex gap-2 mb-2">
              <button
                type="button"
                onClick={() => setCibleType("rayon")}
                style={{
                  background: cibleType === "rayon" ? COLORS.vert : "transparent",
                  color: cibleType === "rayon" ? "#fff" : COLORS.ardoise,
                  borderColor: `${COLORS.vert}55`,
                }}
                className="flex-1 border rounded-lg py-1.5 text-xs font-medium"
              >
                Un rayon
              </button>
              <button
                type="button"
                onClick={() => setCibleType("groupe")}
                style={{
                  background: cibleType === "groupe" ? COLORS.vert : "transparent",
                  color: cibleType === "groupe" ? "#fff" : COLORS.ardoise,
                  borderColor: `${COLORS.vert}55`,
                }}
                className="flex-1 border rounded-lg py-1.5 text-xs font-medium"
              >
                Un groupe de rayons
              </button>
            </div>
          )}

          {cibleType === "groupe" ? (
            <>
              <select
                value={taskGroupId}
                onChange={(e) => setTaskGroupId(e.target.value)}
                className="w-full border rounded-lg px-3 py-2 mb-1 text-sm"
              >
                <option value="">Choisir un groupe…</option>
                {rayonGroups.map((g) => (
                  <option key={g.id} value={g.id}>
                    {g.nom}
                  </option>
                ))}
              </select>
              {taskGroupId && (
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mb-2">
                  Cette tâche sera créée pour : {rayonGroups.find((g) => g.id === taskGroupId)?.rayons.join(", ")}
                </div>
              )}
            </>
          ) : (
            <select
              value={taskRayon}
              onChange={(e) => setTaskRayon(e.target.value)}
              className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
            >
              {RAYONS.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
          )}

          {canManage && (
            <div className="flex gap-2 mb-2">
              <button
                onClick={() => setType("occasionnelle")}
                style={{
                  background: type === "occasionnelle" ? COLORS.vert : "transparent",
                  color: type === "occasionnelle" ? "#fff" : COLORS.vert,
                  borderColor: COLORS.vert,
                }}
                className="flex-1 border rounded-lg py-2 text-xs font-medium"
              >
                Occasionnelle
              </button>
              <button
                onClick={() => setType("periodique")}
                style={{
                  background: type === "periodique" ? COLORS.vert : "transparent",
                  color: type === "periodique" ? "#fff" : COLORS.vert,
                  borderColor: COLORS.vert,
                }}
                className="flex-1 border rounded-lg py-2 text-xs font-medium"
              >
                Périodique
              </button>
            </div>
          )}
          {!canManage && (
            <div style={{ color: COLORS.ardoise, background: `${COLORS.moutarde}18` }} className="text-xs rounded-lg px-3 py-2 mb-2">
              Seuls le chef et le second peuvent créer des tâches périodiques. Ta tâche sera ponctuelle.
            </div>
          )}

          {type === "occasionnelle" ? (
            <div className="mb-2">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Date
              </div>
              <input
                type="date"
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="w-full border rounded-lg px-3 py-2 text-sm"
              />
            </div>
          ) : (
            <div className="mb-2">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Fréquence
              </div>
              <select
                value={frequency}
                onChange={(e) => setFrequency(e.target.value)}
                className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
              >
                <option value="quotidien">Tous les jours</option>
                <option value="hebdomadaire">Certains jours de la semaine</option>
              </select>
              {frequency === "hebdomadaire" && (
                <div className="flex flex-wrap gap-1.5">
                  {JOURS.map((j) => (
                    <button
                      key={j}
                      onClick={() => toggleDay(j)}
                      style={{
                        background: daysOfWeek.includes(j) ? COLORS.vert : "transparent",
                        color: daysOfWeek.includes(j) ? "#fff" : COLORS.ardoise,
                        borderColor: `${COLORS.vert}55`,
                      }}
                      className="border rounded-full px-2.5 py-1 text-xs"
                    >
                      {j.slice(0, 3)}
                    </button>
                  ))}
                </div>
              )}
            </div>
          )}

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Heure (optionnel)
          </div>
          <input
            type="time"
            value={heure}
            onChange={(e) => setHeure(e.target.value)}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
          />

          {canManage && (
            <div className="mb-3">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Assigner à une ou plusieurs personnes (optionnel)
              </div>
              <div className="flex flex-wrap gap-1.5">
                {employees.filter(estVisible).map((e) => (
                  <button
                    key={e.id}
                    type="button"
                    onClick={() => toggleAssigned(e.name)}
                    style={{
                      background: assignedTo.includes(e.name) ? COLORS.vert : "transparent",
                      color: assignedTo.includes(e.name) ? "#fff" : COLORS.ardoise,
                      borderColor: `${COLORS.vert}55`,
                    }}
                    className="border rounded-full px-2.5 py-1 text-xs"
                  >
                    {e.name}
                  </button>
                ))}
              </div>
              {assignedTo.length === 0 && (
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40 mt-1">
                  Personne sélectionnée = tâche ouverte à toute l'équipe du rayon.
                </div>
              )}
            </div>
          )}

          <button onClick={addTask} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Ajouter
          </button>

          </div>
        </div>
      )}


      {!showForm && (
        <button
          onClick={() => setShowForm(true)}
          style={{ background: COLORS.vert, boxShadow: "0 4px 14px rgba(255,56,92,0.4)" }}
          className="fixed bottom-24 right-5 z-30 w-14 h-14 rounded-full flex items-center justify-center text-white"
          aria-label="Ajouter une tâche"
        >
          <Plus size={26} />
        </button>
      )}
    </div>
  );
}

function normalizeText(name) {
  return name
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim();
}

const CEPAGES_INFO = {
  "grenache": {
    origine: "Espagne (Aragon) / Sud de la France",
    profil: "Fruits rouges mûrs, épices douces, garrigue",
    description:
      "Cépage roi du sud de la France, il aime la chaleur et donne des vins généreux, souples, riches en alcool et en fruit. Il apporte de la rondeur, souvent associé à la Syrah et au Mourvèdre.",
  },
  "syrah": {
    origine: "Vallée du Rhône",
    profil: "Poivre noir, violette, fruits noirs",
    description:
      "Cépage structurant à la robe sombre, il apporte tanins fermes, notes poivrées et florales. Il donne de la colonne vertébrale aux assemblages du Rhône et de Provence.",
  },
  "mourvedre": {
    origine: "Espagne / Bandol",
    profil: "Tanins puissants, garrigue, fruits noirs, cuir",
    description:
      "Cépage tardif qui a besoin de beaucoup de soleil, emblématique de Bandol. Il donne des vins tanniques et taillés pour la garde, avec des arômes de garrigue et de cuir qui s'affinent avec le temps.",
  },
  "cinsault": {
    origine: "Sud de la France",
    profil: "Fruité, léger, floral",
    description:
      "Cépage souple et peu tannique, il apporte fraîcheur et fruit aux assemblages, en particulier dans les rosés de Provence où il donne de la légèreté et des notes florales.",
  },
  "rolle": {
    origine: "Provence / Corse (aussi appelé Vermentino)",
    profil: "Agrumes, fleurs blanches, iode",
    description:
      "Cépage blanc méditerranéen à l'acidité fraîche, il donne des vins parfumés aux notes d'agrumes et de fleurs blanches, avec une pointe saline typique des terroirs côtiers.",
  },
  "vermentino": {
    origine: "Italie / Corse / Provence",
    profil: "Agrumes, fleurs blanches, iode",
    description: "Synonyme du Rolle en France. Cépage blanc méditerranéen vif et parfumé, souvent marqué par des notes salines.",
  },
  "marsanne": {
    origine: "Vallée du Rhône",
    profil: "Fruits à noyau, amande, fleurs blanches",
    description: "Cépage blanc ample et gras, il apporte des arômes d'abricot et d'amande, souvent assemblé avec la Roussanne.",
  },
  "clairette": {
    origine: "Sud de la France",
    profil: "Floral, anisé, vif",
    description: "Cépage blanc traditionnel du Midi, il donne des vins vifs aux notes florales et légèrement anisées.",
  },
  "ugni blanc": {
    origine: "Italie (Trebbiano) / Sud de la France",
    profil: "Acidité vive, discret, neutre",
    description: "Cépage blanc très cultivé, à l'acidité marquée et aux arômes discrets. Il sert aussi de base aux eaux-de-vie.",
  },
  "cabernet sauvignon": {
    origine: "Bordeaux",
    profil: "Cassis, poivron, tanins fermes",
    description: "Cépage bordelais de référence, riche en tanins, avec des arômes de cassis et de poivron vert, et une bonne aptitude au vieillissement.",
  },
  "merlot": {
    origine: "Bordeaux",
    profil: "Fruits rouges, rondeur, souplesse",
    description: "Cépage souple et charnu, il apporte rondeur et fruit aux assemblages bordelais, avec des tanins doux.",
  },
  "cabernet franc": {
    origine: "Val de Loire / Bordeaux",
    profil: "Poivron, fruits rouges, notes végétales",
    description: "Cépage aromatique aux notes de poivron et de fruits rouges frais, typique des rouges de Loire.",
  },
  "pinot noir": {
    origine: "Bourgogne",
    profil: "Fruits rouges frais, finesse, sous-bois",
    description: "Cépage délicat et élégant, à l'origine des grands rouges de Bourgogne, fin et sur le fruit rouge frais.",
  },
  "chardonnay": {
    origine: "Bourgogne",
    profil: "Pomme, beurre, silex ou vanille selon l'élevage",
    description: "Cépage blanc très polyvalent : minéral et vif en Chablis, plus beurré et vanillé avec passage en fût ailleurs en Bourgogne.",
  },
  "sauvignon blanc": {
    origine: "Val de Loire / Bordeaux",
    profil: "Agrumes, buis, fruits exotiques",
    description: "Cépage blanc aromatique et vif, aux notes de buis et d'agrumes, emblématique de Sancerre et Pouilly-Fumé.",
  },
  "chenin": {
    origine: "Val de Loire",
    profil: "Coing, miel, acidité vive",
    description: "Cépage blanc polyvalent de Loire, capable de donner des vins secs, moelleux ou effervescents.",
  },
  "gamay": {
    origine: "Beaujolais",
    profil: "Fruits rouges croquants, léger, gouleyant",
    description: "Cépage du Beaujolais, il donne des vins légers et fruités, faciles à boire.",
  },
  "carignan": {
    origine: "Espagne / Languedoc",
    profil: "Fruits noirs, rustique, tannique jeune",
    description: "Cépage méditerranéen rustique, il s'assouplit avec l'âge des vignes et donne des vins de caractère.",
  },
  "viognier": {
    origine: "Vallée du Rhône (Condrieu)",
    profil: "Abricot, fleurs blanches, ampleur",
    description: "Cépage blanc aromatique et gras, emblématique de Condrieu, aux arômes intenses d'abricot.",
  },
  "muscat": {
    origine: "Méditerranée",
    profil: "Raisin frais, floral, très aromatique",
    description: "Famille de cépages très aromatiques, utilisés en vins secs comme en vins doux naturels.",
  },
  "semillon": {
    origine: "Bordeaux",
    profil: "Cire d'abeille, fruits confits, gras",
    description: "Cépage blanc ample et gras, à la base des grands liquoreux de Sauternes comme des blancs secs bordelais.",
  },
  "nielluccio": {
    origine: "Corse",
    profil: "Fruits rouges, épices, tanins fins",
    description: "Cépage corse proche du Sangiovese, il donne des vins aux tanins fins, marqués par le fruit rouge.",
  },
  "tibouren": {
    origine: "Provence (Var)",
    profil: "Épices, garrigue, fruits rouges frais",
    description: "Cépage typiquement varois, star des rosés gastronomiques de Provence, aromatique et délicatement épicé.",
  },
};

const APPELLATIONS_INFO = {
  "bandol": {
    region: "Provence (Var)",
    description: "AOC réputée pour ses rouges de garde à base de Mourvèdre, cultivés sur des restanques face à la mer. Rosés et blancs existent aussi, mais le rouge reste la référence.",
  },
  "cassis": {
    region: "Provence (Bouches-du-Rhône)",
    description: "Petite appellation côtière connue pour ses blancs iodés et minéraux, parfaits avec les produits de la mer.",
  },
  "côtes de provence": {
    region: "Provence",
    description: "La plus vaste appellation de Provence, célèbre pour ses rosés pâles et frais, mais produit aussi des rouges et blancs de qualité.",
  },
  "coteaux varois en provence": {
    region: "Provence (Var)",
    description: "Appellation varoise d'altitude modérée, offrant des rosés frais et des rouges souples issus de Grenache, Cinsault et Syrah.",
  },
  "coteaux d'aix-en-provence": {
    region: "Provence (Bouches-du-Rhône)",
    description: "Appellation provençale aux rosés fruités et rouges méditerranéens, sur un terroir varié entre plaine et collines.",
  },
  "palette": {
    region: "Provence (Bouches-du-Rhône)",
    description: "Micro-appellation autour d'Aix-en-Provence, réputée pour ses vins de garde structurés issus d'un encépagement traditionnel très diversifié.",
  },
  "bellet": {
    region: "Provence (Alpes-Maritimes)",
    description: "Rarissime appellation niçoise en terrasses, cépages autochtones (Braquet, Folle Noire, Rolle) donnant des vins rares et typés.",
  },
  "les baux-de-provence": {
    region: "Provence (Bouches-du-Rhône)",
    description: "Appellation au pied des Alpilles, terrain de prédilection de la viticulture biologique, rouges puissants et rosés méditerranéens.",
  },
  "châteauneuf-du-pape": {
    region: "Vallée du Rhône",
    description: "Appellation prestigieuse du sud Rhône, célèbre pour ses rouges puissants et complexes, assemblages pouvant compter jusqu'à 13 cépages.",
  },
  "côte-rôtie": {
    region: "Vallée du Rhône",
    description: "Appellation nord-rhodanienne sur coteaux escarpés, 100% Syrah, vins structurés et parfumés, parmi les plus grands du Rhône.",
  },
  "condrieu": {
    region: "Vallée du Rhône",
    description: "Petite appellation blanche 100% Viognier, vins amples et aromatiques aux notes d'abricot et de fleurs blanches.",
  },
  "bordeaux": {
    region: "Bordeaux",
    description: "Vaste vignoble structuré en rive gauche (Cabernet Sauvignon dominant) et rive droite (Merlot dominant), du vin de tous les jours aux grands crus.",
  },
  "sauternes": {
    region: "Bordeaux",
    description: "Appellation de vins liquoreux issus de raisins botrytisés (pourriture noble), Sémillon et Sauvignon, vins riches et complexes de longue garde.",
  },
  "bourgogne": {
    region: "Bourgogne",
    description: "Vignoble morcelé en climats précis, Pinot Noir pour les rouges et Chardonnay pour les blancs, référence mondiale de l'expression du terroir.",
  },
  "chablis": {
    region: "Bourgogne",
    description: "Appellation blanche du nord de la Bourgogne sur sol calcaire (kimméridgien), Chardonnay vif, minéral et tendu.",
  },
  "sancerre": {
    region: "Val de Loire",
    description: "Appellation blanche de référence pour le Sauvignon Blanc, vins vifs aux notes d'agrumes et de buis ; produit aussi des rouges légers en Pinot Noir.",
  },
  "vouvray": {
    region: "Val de Loire",
    description: "Appellation à base de Chenin, déclinée en sec, demi-sec, moelleux ou effervescent selon les millésimes.",
  },
  "champagne": {
    region: "Champagne",
    description: "Vins effervescents de méthode traditionnelle, assemblage de Chardonnay, Pinot Noir et Pinot Meunier, référence mondiale du vin de fête.",
  },
  "alsace": {
    region: "Alsace",
    description: "Vignoble spécialisé dans les cépages aromatiques vinifiés en blancs secs (Riesling, Gewurztraminer, Pinot Gris, Muscat), souvent mono-cépages.",
  },
  "beaujolais": {
    region: "Beaujolais",
    description: "Vignoble 100% Gamay, vins légers et fruités souvent issus de macération carbonique, dont le célèbre Beaujolais Nouveau.",
  },
  "languedoc": {
    region: "Languedoc",
    description: "Vaste vignoble méditerranéen, cépages du Sud (Grenache, Syrah, Carignan, Mourvèdre), rouges généreux et rosés faciles à boire.",
  },
  "patrimonio": {
    region: "Corse",
    description: "Appellation corse réputée pour ses rouges de Nielluccio, structurés et épicés, ainsi que ses blancs de Vermentino.",
  },
  "ajaccio": {
    region: "Corse",
    description: "Appellation autour d'Ajaccio, cépage Sciaccarello dominant pour des rouges fins et épicés typiques du sud de la Corse.",
  },
};

function findAppellationInfo(text) {
  if (!text) return null;
  const norm = normalizeText(text);
  const key = Object.keys(APPELLATIONS_INFO).find((k) => norm.includes(k));
  return key ? APPELLATIONS_INFO[key] : null;
}

function findCepageInfo(text) {
  if (!text) return null;
  const norm = normalizeText(text);
  return CEPAGES_INFO[norm] || null;
}

function promoStatus(promo, today) {
  if (today < promo.dateDebut) return "À venir";
  if (today > promo.dateFin) return "Terminée";
  return "En cours";
}

function joursRestants(dateFin, today) {
  const diff = Math.ceil((new Date(dateFin) - new Date(today)) / (1000 * 60 * 60 * 24));
  return diff;
}

const PROMO_STATUS_COLOR = {
  "En cours": "#00A699",
  "À venir": "#FFB400",
  "Terminée": "#9A9186",
};

function PromosTab({ me, promos, savePromos, products }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [selectedId, setSelectedId] = useState(null);
  const [search, setSearch] = useState("");
  const [statusFilter, setStatusFilter] = useState("Toutes");
  const [showScanPromo, setShowScanPromo] = useState(false);
  const [scanPromoNotice, setScanPromoNotice] = useState("");
  const [produitInput, setProduitInput] = useState("");
  const [form, setForm] = useState({
    nom: "",
    produits: [],
    reduction: "",
    conditions: "",
    dateDebut: todayKey(),
    dateFin: todayKey(),
  });

  const today = todayKey();

  const resetForm = () =>
    setForm({ nom: "", produits: [], reduction: "", conditions: "", dateDebut: today, dateFin: today });

  const openNewForm = () => {
    resetForm();
    setEditingId(null);
    setShowForm(true);
  };

  const openEditForm = (promo) => {
    setForm({
      nom: promo.nom,
      produits: promo.produits && promo.produits.length > 0 ? promo.produits : promo.produit ? [promo.produit] : [],
      reduction: promo.reduction,
      conditions: promo.conditions,
      dateDebut: promo.dateDebut,
      dateFin: promo.dateFin,
    });
    setEditingId(promo.id);
    setSelectedId(null);
    setShowForm(true);
  };

  const ajouterProduitManuel = () => {
    const nom = produitInput.trim();
    if (!nom) return;
    setForm((f) => (f.produits.includes(nom) ? f : { ...f, produits: [...f.produits, nom] }));
    setProduitInput("");
  };

  const retirerProduit = (nom) => {
    setForm((f) => ({ ...f, produits: f.produits.filter((p) => p !== nom) }));
  };

  const handleScanPromoDetected = (code) => {
    setShowScanPromo(false);
    const trimmed = code.trim();
    const match = products.find((p) => p.reference && p.reference.trim() === trimmed);
    if (match) {
      setForm((f) => (f.produits.includes(match.nom) ? f : { ...f, produits: [...f.produits, match.nom] }));
      setScanPromoNotice(`« ${match.nom} » ajouté à la promo.`);
    } else {
      setScanPromoNotice("Aucun produit trouvé pour ce code-barres.");
    }
    setTimeout(() => setScanPromoNotice(""), 3000);
  };

  const savePromo = async () => {
    if (!form.nom.trim() || !form.dateDebut || !form.dateFin) return;
    if (editingId) {
      const next = promos.map((p) =>
        p.id === editingId
          ? {
              ...p,
              nom: form.nom.trim(),
              produits: form.produits,
              reduction: form.reduction.trim(),
              conditions: form.conditions.trim(),
              dateDebut: form.dateDebut,
              dateFin: form.dateFin,
            }
          : p
      );
      await savePromos(next);
    } else {
      const promo = {
        id: uid(),
        nom: form.nom.trim(),
        produits: form.produits,
        reduction: form.reduction.trim(),
        conditions: form.conditions.trim(),
        dateDebut: form.dateDebut,
        dateFin: form.dateFin,
        addedBy: me.name,
      };
      await savePromos([...promos, promo]);
    }
    resetForm();
    setEditingId(null);
    setShowForm(false);
  };

  const removePromo = async (id) => {
    await savePromos(promos.filter((p) => p.id !== id));
    if (selectedId === id) setSelectedId(null);
  };

  const statusOrder = { "En cours": 0, "À venir": 1, "Terminée": 2 };

  const filtered = promos
    .map((p) => ({ ...p, status: promoStatus(p, today) }))
    .filter((p) => statusFilter === "Toutes" || p.status === statusFilter)
    .filter((p) => {
      const q = search.trim().toLowerCase();
      if (!q) return true;
      return (
        p.nom.toLowerCase().includes(q) ||
        (p.produits && p.produits.some((pr) => pr.toLowerCase().includes(q))) ||
        (p.produit && p.produit.toLowerCase().includes(q))
      );
    })
    .sort((a, b) => statusOrder[a.status] - statusOrder[b.status] || a.dateFin.localeCompare(b.dateFin));

  const selected = promos.find((p) => p.id === selectedId);
  const selectedStatus = selected ? promoStatus(selected, today) : null;
  const selectedJours = selected ? joursRestants(selected.dateFin, today) : null;

  const enCoursBientotFini = promos.filter((p) => {
    const s = promoStatus(p, today);
    return s === "En cours" && joursRestants(p.dateFin, today) <= 2;
  });

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        {promos.length} promotion{promos.length > 1 ? "s" : ""}
      </div>

      {enCoursBientotFini.length > 0 && (
        <div
          style={{ background: `${COLORS.tomate}18`, borderLeft: `3px solid ${COLORS.tomate}` }}
          className="rounded-lg px-3 py-2 mb-3"
        >
          <div style={{ color: COLORS.tomate }} className="text-xs font-semibold flex items-center gap-1.5 mb-1">
            <Bell size={13} /> Se terminent bientôt
          </div>
          {enCoursBientotFini.map((p) => {
            const j = joursRestants(p.dateFin, today);
            return (
              <div key={p.id} style={{ color: COLORS.ardoise }} className="text-xs">
                {p.nom} — {j <= 0 ? "se termine aujourd'hui" : `finit dans ${j} jour${j > 1 ? "s" : ""}`}
              </div>
            );
          })}
        </div>
      )}

      <div className="relative mb-2">
        <Search size={14} style={{ position: "absolute", left: 10, top: 10 }} color={COLORS.ardoise} className="opacity-40" />
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Rechercher une promotion, un produit…"
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg pl-8 pr-3 py-2 text-sm outline-none"
        />
      </div>

      <div className="flex flex-wrap gap-1.5 mb-3">
        {["Toutes", "En cours", "À venir", "Terminée"].map((s) => (
          <button
            key={s}
            onClick={() => setStatusFilter(s)}
            style={{
              background: statusFilter === s ? COLORS.vert : "transparent",
              color: statusFilter === s ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.vert}55`,
            }}
            className="border rounded-full px-3 py-1 text-xs font-medium"
          >
            {s}
          </button>
        ))}
      </div>

      {filtered.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-3">
          Aucune promotion trouvée
        </div>
      )}

      {filtered.map((p) => {
        const j = joursRestants(p.dateFin, today);
        return (
          <Etiquette
            key={p.id}
            accent={PROMO_STATUS_COLOR[p.status]}
            className="mb-2 p-3"
            style={{ cursor: "pointer" }}
          >
            <div onClick={() => setSelectedId(p.id)} className="flex items-start justify-between gap-2">
              <div className="flex-1 min-w-0">
                <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold truncate">
                  {p.nom}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 flex items-center gap-2 flex-wrap mt-0.5">
                  <span
                    style={{ background: `${PROMO_STATUS_COLOR[p.status]}22`, color: PROMO_STATUS_COLOR[p.status] }}
                    className="px-1.5 py-0.5 rounded text-[10px] font-medium"
                  >
                    {p.status}
                  </span>
                  {p.reduction && (
                    <span style={{ color: COLORS.moutarde }} className="font-medium">
                      {p.reduction}
                    </span>
                  )}
                  {p.produits && p.produits.length > 0 && <span>{p.produits.join(", ")}</span>}
                  {!p.produits?.length && p.produit && <span>{p.produit}</span>}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40 mt-0.5">
                  Jusqu'au {p.dateFin}
                  {p.status === "En cours" && j <= 2 ? ` · finit dans ${j <= 0 ? "moins d'1 jour" : j + " jour" + (j > 1 ? "s" : "")}` : ""}
                </div>
              </div>
            </div>
          </Etiquette>
        );
      })}

      {!showForm ? (
        <button
          onClick={openNewForm}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mt-2"
        >
          <Plus size={16} /> Ajouter une promotion
        </button>
      ) : (
        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mt-2 shadow">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              {editingId ? "Modifier la promotion" : "Nouvelle promotion"}
            </div>
            <button
              onClick={() => {
                setShowForm(false);
                setEditingId(null);
              }}
            >
              <X size={16} />
            </button>
          </div>

          <input
            value={form.nom}
            onChange={(e) => setForm({ ...form, nom: e.target.value })}
            placeholder="Nom de la promotion (ex: Semaine des pâtes)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Produits concernés (optionnel)
          </div>
          <div className="flex gap-2 mb-2">
            <input
              value={produitInput}
              onChange={(e) => setProduitInput(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && (e.preventDefault(), ajouterProduitManuel())}
              placeholder="Nom du produit…"
              list="produits-suggestions"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <button
              type="button"
              onClick={ajouterProduitManuel}
              style={{ background: COLORS.vert }}
              className="text-white rounded-lg px-3 shrink-0"
              aria-label="Ajouter le produit"
            >
              <Plus size={16} />
            </button>
            <button
              type="button"
              onClick={() => setShowScanPromo(true)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="border rounded-lg px-3 shrink-0"
              aria-label="Scanner un produit"
            >
              <ScanLine size={16} />
            </button>
          </div>
          <datalist id="produits-suggestions">
            {products.map((prod) => (
              <option key={prod.id} value={prod.nom} />
            ))}
          </datalist>

          {scanPromoNotice && (
            <div style={{ color: COLORS.vertClair }} className="text-xs mb-2">
              {scanPromoNotice}
            </div>
          )}

          {form.produits.length > 0 && (
            <div className="flex flex-wrap gap-1.5 mb-2">
              {form.produits.map((p) => (
                <span
                  key={p}
                  style={{ background: `${COLORS.vert}18`, color: COLORS.vert }}
                  className="flex items-center gap-1 px-2.5 py-1 rounded-full text-xs"
                >
                  {p}
                  <button type="button" onClick={() => retirerProduit(p)}>
                    <X size={11} />
                  </button>
                </span>
              ))}
            </div>
          )}

          {showScanPromo && (
            <ScanModal onDetected={handleScanPromoDetected} onClose={() => setShowScanPromo(false)} />
          )}

          <input
            value={form.reduction}
            onChange={(e) => setForm({ ...form, reduction: e.target.value })}
            placeholder="Réduction (ex: -20%, 2 achetés = 1 offert…)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <textarea
            value={form.conditions}
            onChange={(e) => setForm({ ...form, conditions: e.target.value })}
            placeholder="Conditions (ex: dans la limite des stocks, hors carte de fidélité…)"
            rows={2}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none resize-none"
          />

          <div className="flex gap-2 mb-3">
            <div className="flex-1">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Début
              </div>
              <input
                type="date"
                value={form.dateDebut}
                onChange={(e) => setForm({ ...form, dateDebut: e.target.value })}
                className="w-full border rounded-lg px-3 py-2 text-sm"
              />
            </div>
            <div className="flex-1">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Fin
              </div>
              <input
                type="date"
                value={form.dateFin}
                onChange={(e) => setForm({ ...form, dateFin: e.target.value })}
                className="w-full border rounded-lg px-3 py-2 text-sm"
              />
            </div>
          </div>

          <button onClick={savePromo} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            {editingId ? "Enregistrer les modifications" : "Ajouter la promotion"}
          </button>
        </div>
      )}

      {selected && (
        <div
          className="fixed inset-0 flex items-end sm:items-center justify-center z-20"
          style={{ background: "rgba(38,36,33,0.45)" }}
          onClick={() => setSelectedId(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: "20px 20px 0 0", maxWidth: 440 }}
            className="w-full sm:rounded-2xl p-6 max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-start justify-between mb-1">
              <div
                style={{ background: `${PROMO_STATUS_COLOR[selectedStatus]}22`, color: PROMO_STATUS_COLOR[selectedStatus] }}
                className="px-2 py-0.5 rounded text-xs font-medium"
              >
                {selectedStatus}
              </div>
              <button onClick={() => setSelectedId(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>

            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl mb-1">
              {selected.nom}
            </div>

            {selected.produits && selected.produits.length > 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-70 mb-3">
                {selected.produits.join(", ")}
              </div>
            )}
            {(!selected.produits || selected.produits.length === 0) && selected.produit && (
              <div style={{ color: COLORS.ardoise }} className="text-sm opacity-70 mb-3">
                {selected.produit}
              </div>
            )}

            {selected.reduction && (
              <div className="mb-3">
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                  Réduction
                </div>
                <div style={{ color: COLORS.moutarde }} className="text-lg font-semibold">
                  {selected.reduction}
                </div>
              </div>
            )}

            <div className="flex items-start gap-2 mb-3">
              <Clock size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
              <div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                  Période
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-sm">
                  Du {selected.dateDebut} au {selected.dateFin}
                </div>
                {selectedStatus === "En cours" && (
                  <div style={{ color: selectedJours <= 2 ? COLORS.tomate : COLORS.ardoise }} className="text-xs font-medium mt-0.5 flex items-center gap-1">
                    {selectedJours <= 2 && <Bell size={11} />}
                    {selectedJours <= 0 ? "Se termine aujourd'hui" : `Finit dans ${selectedJours} jour${selectedJours > 1 ? "s" : ""}`}
                  </div>
                )}
              </div>
            </div>

            {selected.conditions && (
              <div className="flex items-start gap-2 mb-4">
                <AlertTriangle size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-0.5">
                    Conditions
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm leading-relaxed">
                    {selected.conditions}
                  </div>
                </div>
              </div>
            )}

            <div className="flex gap-2 mt-2">
              <button
                onClick={() => openEditForm(selected)}
                style={{ borderColor: COLORS.vert, color: COLORS.vert }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Pencil size={14} /> Modifier
              </button>
              <button
                onClick={() => removePromo(selected.id)}
                style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Trash2 size={14} /> Retirer
              </button>
            </div>
          </div>
        </div>
      )}

      {!showForm && (
        <button
          onClick={openNewForm}
          style={{ background: COLORS.vert, boxShadow: "0 4px 14px rgba(255,56,92,0.4)" }}
          className="fixed bottom-24 right-5 z-30 w-14 h-14 rounded-full flex items-center justify-center text-white"
          aria-label="Ajouter une promotion"
        >
          <Plus size={26} />
        </button>
      )}
    </div>
  );
}

function ScanModal({ onDetected, onClose }) {
  const videoRef = useRef(null);
  const readerRef = useRef(null);
  const controlsRef = useRef(null);
  const detectedRef = useRef(false);
  const [supported, setSupported] = useState(true);
  const [errorMsg, setErrorMsg] = useState("");
  const [manualCode, setManualCode] = useState("");

  useEffect(() => {
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        readerRef.current = reader;
        const controls = await demarrerScan(reader, videoRef.current,
          (result, err) => {
            if (cancelled || detectedRef.current) return;
            if (result) {
              detectedRef.current = true;
              onDetected(result.getText());
            }
            // NotFoundException est normal à chaque frame sans code détecté, on l'ignore
          }
        );
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setErrorMsg(erreurCamera(e));
        setSupported(false);
      }
    }

    start();

    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [onDetected]);

  const submitManual = () => {
    if (!manualCode.trim()) return;
    onDetected(manualCode.trim());
  };

  return (
    <div
      className="fixed inset-0 flex items-center justify-center p-4"
      style={{ background: "rgba(38,36,33,0.75)", zIndex: 60 }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, maxWidth: 420 }}
        className="w-full rounded-2xl p-5"
      >
        <div className="flex items-center justify-between mb-3">
          <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-xl">
            Scanner un code-barres
          </div>
          <button onClick={onClose}>
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>

        {supported ? (
          <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
            <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
            <div
              className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
              style={{ borderColor: COLORS.moutarde, height: 70 }}
            />
          </div>
        ) : (
          <div
            style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
            className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2"
          >
            <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
            <div>
              {errorMsg ||
                "Le scan caméra n'est pas disponible sur ce navigateur/appareil. Saisis le code manuellement ci-dessous."}
            </div>
          </div>
        )}

        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
          Ou saisis le code manuellement
        </div>
        <div className="flex gap-2">
          <input
            value={manualCode}
            onChange={(e) => setManualCode(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && submitManual()}
            placeholder="Ex: 3245678901234"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
          />
          <button onClick={submitManual} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
            OK
          </button>
        </div>
      </div>
    </div>
  );
}

function getProductRayons(p) {
  if (p.rayons && p.rayons.length > 0) return p.rayons;
  return p.rayon ? [p.rayon] : [];
}

function inventaireItems(session, products) {
  return session.rayon === "Tous" ? products : products.filter((p) => getProductRayons(p).includes(session.rayon));
}

function printPriceLabel(product) {
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Étiquette — ${product.nom}</title>
    <style>
      body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#222;}
      .printBtn{background:#FF385C;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:20px;}
      @media print { .printBtn { display:none; } }
      .label{border:2px solid #222; border-radius:12px; padding:20px; max-width:320px; text-align:center;}
      .nom{font-size:18px;font-weight:700;margin-bottom:6px;}
      .origine{font-size:12px;color:#555;margin-bottom:12px;}
      .prix{font-size:40px;font-weight:800;color:#C1291E;margin-bottom:8px;}
      .ref{font-size:11px;color:#888;letter-spacing:1px;}
    </style>
    </head><body>
      <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
      <div class="label">
        <div class="nom">${product.nom}</div>
        ${product.origine ? `<div class="origine">${product.origine}</div>` : ""}
        <div class="prix">${product.prix || "—"}</div>
        ${product.reference ? `<div class="ref">${product.reference}</div>` : ""}
      </div>
    </body></html>`;
  const win = window.open("", "_blank");
  if (!win) {
    alert("La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page, puis réessaie.");
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
}

function printInventoryPDF(session, products) {
  const items = inventaireItems(session, products);
  const rows = items
    .map((p) => {
      const qte = session.counts?.[p.id];
      return `<tr><td>${p.nom}</td><td>${getProductRayons(p).join(", ")}</td><td>${p.reference || ""}</td><td style="text-align:right">${
        qte === undefined || qte === "" ? "—" : qte
      }</td></tr>`;
    })
    .join("");
  const dateFinLabel = session.dateFin ? new Date(session.dateFin).toLocaleString("fr-FR") : "en cours";
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Inventaire ${session.rayon}</title>
    <style>
      body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#262421;}
      h1{font-size:20px;margin:0 0 4px;}
      .meta{font-size:12px;color:#666;margin-bottom:16px;}
      table{width:100%;border-collapse:collapse;font-size:13px;}
      th,td{border-bottom:1px solid #ddd;padding:6px 8px;text-align:left;}
      th{background:#f4f1e7;}
      .printBtn{background:#1F4D36;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:16px;}
      @media print { .printBtn { display:none; } }
    </style>
    </head><body>
      <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
      <h1>MyÉpicerie — Inventaire</h1>
      <div class="meta">Rayon : ${session.rayon} · Réalisé par ${session.startedBy} · terminé le ${dateFinLabel}</div>
      <table>
        <thead><tr><th>Produit</th><th>Rayon</th><th>Référence</th><th style="text-align:right">Quantité</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </body></html>`;

  const win = window.open("", "_blank");
  if (!win) {
    alert(
      "La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page dans ton navigateur, puis réessaie."
    );
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
}

function downloadInventoryExcel(session, products) {
  const items = inventaireItems(session, products);
  const data = items.map((p) => ({
    Produit: p.nom,
    Rayon: getProductRayons(p).join(", "),
    Référence: p.reference || "",
    Quantité: session.counts?.[p.id] ?? "",
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Inventaire");
  const datePart = (session.dateFin || session.dateDebut || "").slice(0, 10);
  XLSX.writeFile(wb, `inventaire-${session.rayon.replace(/\s+/g, "-")}-${datePart}.xlsx`);
}

function printRapportEmployePDF(employee, taches) {
  const rows = taches
    .map(
      (t) =>
        `<tr><td>${new Date(t.date).toLocaleDateString("fr-FR")}</td><td>${t.label}</td><td>${t.rayon}</td></tr>`
    )
    .join("");
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Rapport ${employee.name}</title>
    <style>
      body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#262421;}
      h1{font-size:20px;margin:0 0 4px;}
      .meta{font-size:12px;color:#666;margin-bottom:16px;}
      table{width:100%;border-collapse:collapse;font-size:13px;}
      th,td{border-bottom:1px solid #ddd;padding:6px 8px;text-align:left;}
      th{background:#f4f1e7;}
      .printBtn{background:#1F4D36;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:16px;}
      @media print { .printBtn { display:none; } }
    </style>
    </head><body>
      <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
      <h1>MyÉpicerie — Rapport de suivi</h1>
      <div class="meta">Employé : ${employee.name} (${employee.role || "Employé"}) · Rayon : ${employee.rayon || "—"} · ${taches.length} tâche${taches.length > 1 ? "s" : ""} terminée${taches.length > 1 ? "s" : ""}</div>
      <table>
        <thead><tr><th>Date</th><th>Tâche</th><th>Rayon</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </body></html>`;

  const win = window.open("", "_blank");
  if (!win) {
    alert(
      "La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page dans ton navigateur, puis réessaie."
    );
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
}

function downloadRapportEmployeExcel(employee, taches) {
  const data = taches.map((t) => ({
    Date: new Date(t.date).toLocaleDateString("fr-FR"),
    Tâche: t.label,
    Rayon: t.rayon,
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Rapport");
  XLSX.writeFile(wb, `rapport-${employee.name.replace(/\s+/g, "-")}.xlsx`);
}

function printReapproSessionPDF(session) {
  const rows = session.items
    .map(
      (it) =>
        `<tr><td>${it.label}</td><td>${it.rayon}</td><td style="text-align:right">${it.quantite || 1} ${it.unite || "Pack"}${(it.quantite || 1) > 1 ? "s" : ""}</td></tr>`
    )
    .join("");
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Réappro ${session.date}</title>
    <style>
      body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#262421;}
      h1{font-size:20px;margin:0 0 4px;}
      .meta{font-size:12px;color:#666;margin-bottom:16px;}
      table{width:100%;border-collapse:collapse;font-size:13px;}
      th,td{border-bottom:1px solid #ddd;padding:6px 8px;text-align:left;}
      th{background:#f4f1e7;}
      .printBtn{background:#1F4D36;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:16px;}
      @media print { .printBtn { display:none; } }
    </style>
    </head><body>
      <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
      <h1>MyÉpicerie — Réapprovisionnement réserve</h1>
      <div class="meta">Date : ${new Date(session.date).toLocaleDateString("fr-FR")} · Fait par : ${session.startedBy} · ${session.items.length} article${session.items.length > 1 ? "s" : ""} retiré${session.items.length > 1 ? "s" : ""}</div>
      <table>
        <thead><tr><th>Article</th><th>Rayon</th><th style="text-align:right">Quantité</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </body></html>`;

  const win = window.open("", "_blank");
  if (!win) {
    alert(
      "La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page dans ton navigateur, puis réessaie."
    );
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
}

function downloadReapproSessionExcel(session) {
  const data = session.items.map((it) => ({
    Article: it.label,
    Rayon: it.rayon,
    Quantité: `${it.quantite || 1} ${it.unite || "Pack"}${(it.quantite || 1) > 1 ? "s" : ""}`,
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Réappro");
  XLSX.writeFile(wb, `reappro-${session.date}.xlsx`);
}

function printManquesPDF(manquesNonResolus) {
  const rows = manquesNonResolus
    .map(
      (m) =>
        `<tr><td>${m.label}</td><td>${m.rayon}</td><td>${new Date(m.createdAt).toLocaleDateString("fr-FR")}</td><td>${m.reportedBy}</td></tr>`
    )
    .join("");
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Manques réserve</title>
    <style>
      body{font-family: Arial, Helvetica, sans-serif; padding: 24px; color:#262421;}
      h1{font-size:20px;margin:0 0 4px;}
      .meta{font-size:12px;color:#666;margin-bottom:16px;}
      table{width:100%;border-collapse:collapse;font-size:13px;}
      th,td{border-bottom:1px solid #ddd;padding:6px 8px;text-align:left;}
      th{background:#f4f1e7;}
      .printBtn{background:#1F4D36;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer;margin-bottom:16px;}
      @media print { .printBtn { display:none; } }
    </style>
    </head><body>
      <button class="printBtn" onclick="window.print()">Imprimer / Enregistrer en PDF</button>
      <h1>MyÉpicerie — Articles manquants en réserve</h1>
      <div class="meta">${manquesNonResolus.length} article${manquesNonResolus.length > 1 ? "s" : ""} signalé${manquesNonResolus.length > 1 ? "s" : ""} manquant${manquesNonResolus.length > 1 ? "s" : ""}</div>
      <table>
        <thead><tr><th>Article</th><th>Rayon</th><th>Signalé le</th><th>Par</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
    </body></html>`;

  const win = window.open("", "_blank");
  if (!win) {
    alert(
      "La fenêtre n'a pas pu s'ouvrir (pop-up bloqué). Autorise les pop-ups pour cette page dans ton navigateur, puis réessaie."
    );
    return;
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
}

function downloadManquesExcel(manquesNonResolus) {
  const data = manquesNonResolus.map((m) => ({
    Article: m.label,
    Rayon: m.rayon,
    "Signalé le": new Date(m.createdAt).toLocaleDateString("fr-FR"),
    Par: m.reportedBy,
  }));
  const ws = XLSX.utils.json_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Manques");
  XLSX.writeFile(wb, `manques-reserve-${todayKey()}.xlsx`);
}

function InventaireSetupModal({ me, products, inventaires, saveInventaires, adminCode, onEnter, onClose, setTab }) {
  const [rayonChoisi, setRayonChoisi] = useState("Tous");
  const [showHistorique, setShowHistorique] = useState(false);
  const [expandedHistId, setExpandedHistId] = useState(null);
  const [codeInput, setCodeInput] = useState("");
  const [error, setError] = useState("");

  const session = inventaires.find((iv) => iv.status === "en cours");
  const historique = inventaires
    .filter((iv) => iv.status === "terminé")
    .sort((a, b) => new Date(b.dateFin) - new Date(a.dateFin));

  const demarrer = async () => {
    setError("");
    if (!adminCode) {
      setError("Aucun code admin n'a encore été généré. Demande au chef de le générer depuis son profil.");
      return;
    }
    if (codeInput.trim() !== adminCode) {
      setError("Code admin incorrect.");
      return;
    }
    const nouvelle = {
      id: uid(),
      rayon: rayonChoisi,
      dateDebut: new Date().toISOString(),
      dateFin: null,
      startedBy: me.name,
      status: "en cours",
      counts: {},
    };
    await saveInventaires([...inventaires, nouvelle]);
    setCodeInput("");
    onEnter();
  };

  const annuler = async () => {
    await saveInventaires(inventaires.filter((iv) => iv.id !== session.id));
  };

  const produitsConcernes = session
    ? session.rayon === "Tous"
      ? products
      : products.filter((p) => getProductRayons(p).includes(session.rayon))
    : [];
  const compte = session
    ? Object.values(session.counts || {}).filter((v) => v !== undefined && v !== "").length
    : 0;

  return (
    <div
      className="fixed inset-0 flex items-end sm:items-center justify-center z-30"
      style={{ background: "rgba(38,36,33,0.6)" }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, borderRadius: "20px 20px 0 0", maxWidth: 480 }}
        className="w-full sm:rounded-2xl p-6 max-h-[90vh] overflow-y-auto"
      >
        <div className="flex items-center justify-between mb-4">
          <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl flex items-center gap-2">
            <ClipboardList size={20} /> Inventaire
          </div>
          <button onClick={onClose}>
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>

        {!session ? (
          <>
            <div style={{ color: COLORS.ardoise }} className="text-sm mb-3">
              Choisis le périmètre à compter. L'app passera en mode scan plein écran : scanne chaque produit, entre la quantité, et passe au suivant.
            </div>
            <select
              value={rayonChoisi}
              onChange={(e) => setRayonChoisi(e.target.value)}
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
            >
              <option value="Tous">Tous les rayons</option>
              {RAYONS.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Code admin du chef
            </div>
            <input
              value={codeInput}
              onChange={(e) => setCodeInput(e.target.value)}
              placeholder="Code à 6 chiffres"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
            />
            {error && (
              <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
                <AlertTriangle size={12} /> {error}
              </div>
            )}
            <button onClick={demarrer} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-4">
              Initier un inventaire
            </button>
          </>
        ) : (
          <>
            <div
              style={{ background: `${COLORS.moutarde}18`, borderLeft: `3px solid ${COLORS.moutarde}` }}
              className="rounded-lg px-3 py-2 mb-3 text-xs"
            >
              <div style={{ color: COLORS.ardoise }}>
                <span className="font-semibold">{session.rayon}</span> · démarré par {session.startedBy}
              </div>
              <div style={{ color: COLORS.ardoise }} className="opacity-70 mt-0.5">
                {compte} / {produitsConcernes.length} produits comptés
              </div>
            </div>
            <div className="flex gap-2 mb-4">
              <button
                onClick={annuler}
                style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium"
              >
                Annuler l'inventaire
              </button>
              <button onClick={onEnter} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2 text-sm font-medium">
                Reprendre le scan
              </button>
            </div>
          </>
        )}

        {historique.length > 0 && (
          <div>
            <button
              onClick={() => setShowHistorique(!showHistorique)}
              style={{ color: COLORS.vert }}
              className="text-xs font-medium mb-2"
            >
              {showHistorique ? "Masquer" : "Voir"} l'historique ({historique.length})
            </button>
            {showHistorique &&
              historique.map((iv) => (
                <Etiquette key={iv.id} accent={COLORS.vertClair} className="mb-2 p-3">
                  <div
                    onClick={() => setExpandedHistId(expandedHistId === iv.id ? null : iv.id)}
                    className="flex items-center justify-between cursor-pointer"
                  >
                    <div>
                      <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                        {iv.rayon}
                      </div>
                      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                        {new Date(iv.dateFin).toLocaleDateString("fr-FR")} · par {iv.startedBy} ·{" "}
                        {Object.keys(iv.counts || {}).length} produit
                        {Object.keys(iv.counts || {}).length > 1 ? "s" : ""} compté
                        {Object.keys(iv.counts || {}).length > 1 ? "s" : ""}
                      </div>
                    </div>
                  </div>
                  {expandedHistId === iv.id && (
                    <div className="mt-2 pt-2" style={{ borderTop: `1px solid ${COLORS.vert}22` }}>
                      {Object.entries(iv.counts || {}).map(([pid, qte]) => {
                        const prod = products.find((p) => p.id === pid);
                        return (
                          <div key={pid} style={{ color: COLORS.ardoise }} className="text-xs flex justify-between py-0.5">
                            <span>{prod ? prod.nom : "Produit supprimé"}</span>
                            <span className="font-medium">{qte}</span>
                          </div>
                        );
                      })}
                      <div className="flex gap-2 mt-2">
                        <button
                          onClick={() => {
                            printInventoryPDF(iv, products);
                            if (setTab) setTab("accueil");
                          }}
                          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                          className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
                        >
                          <Printer size={12} /> PDF
                        </button>
                        <button
                          onClick={() => downloadInventoryExcel(iv, products)}
                          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                          className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
                        >
                          <FileSpreadsheet size={12} /> Excel
                        </button>
                      </div>
                    </div>
                  )}
                </Etiquette>
              ))}
          </div>
        )}
      </div>
    </div>
  );
}

function QuickAddScreen({ me, products, saveProducts, tasks, saveTasks, onExit }) {
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const [sessionRayon, setSessionRayon] = useState(null);
  const [rayonChoisi, setRayonChoisi] = useState(RAYONS[0]);
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [manualCode, setManualCode] = useState("");
  const [draft, setDraft] = useState(null); // { reference, nom }
  const [lookupInProgress, setLookupInProgress] = useState(false);
  const [sessionCount, setSessionCount] = useState(0);
  const [flashNotice, setFlashNotice] = useState("");

  const handleCode = useCallback(
    async (code) => {
      if (pausedRef.current) return;
      pausedRef.current = true;
      const trimmed = code.trim();

      const existant = products.find((p) => p.reference && p.reference.trim() === trimmed);
      if (existant) {
        setFlashNotice(`Déjà dans la liste : ${existant.nom}`);
        setTimeout(() => {
          setFlashNotice("");
          pausedRef.current = false;
        }, 1400);
        return;
      }

      setLookupInProgress(true);
      setDraft({ reference: trimmed, nom: "" });

      try {
        const res = await fetch(
          `https://world.openfoodfacts.org/api/v2/product/${trimmed}.json?fields=product_name,brands`
        );
        const data = await res.json();
        if (data && data.status === 1 && data.product) {
          const nomTrouve = [data.product.product_name, data.product.brands].filter(Boolean).join(" — ");
          setDraft((d) => (d ? { ...d, nom: nomTrouve || d.nom } : d));
        }
      } catch (e) {
        // recherche indisponible, le nom reste à saisir manuellement
      } finally {
        setLookupInProgress(false);
      }
    },
    [products]
  );

  useEffect(() => {
    if (!sessionRayon) return;
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current, (result) => {
          if (cancelled || pausedRef.current) return;
          if (result) handleCode(result.getText());
        });
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }

    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode, sessionRayon]);

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
    setManualCode("");
  };

  const annulerDraft = () => {
    setDraft(null);
    pausedRef.current = false;
  };

  const confirmerAjout = async () => {
    if (!draft || !draft.nom.trim()) return;
    const nouveauProduit = {
      id: uid(),
      nom: draft.nom.trim(),
      rayons: [sessionRayon],
      reference: draft.reference,
      origine: "",
      allergenes: "",
      description: "",
      dlc: "",
      addedBy: me.name,
      history: [],
    };
    await saveProducts([...products, nouveauProduit]);
    setSessionCount((c) => c + 1);
    setDraft(null);
    pausedRef.current = false;
  };

  if (!sessionRayon) {
    return (
      <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
        <style>{FONT_IMPORT}</style>
        <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold text-white">
            Ajout rapide
          </div>
          <button onClick={onExit} className="text-white">
            <X size={22} />
          </button>
        </div>
        <div className="flex-1 flex flex-col items-center justify-center p-6">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1 text-center">
            Pour quel rayon vas-tu scanner des produits ?
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4 text-center">
            Tous les produits ajoutés durant cette séance seront affectés à ce rayon.
          </div>
          <select
            value={rayonChoisi}
            onChange={(e) => setRayonChoisi(e.target.value)}
            style={{ borderColor: `${COLORS.vert}33`, maxWidth: 320 }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
          >
            {RAYONS.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>
          <button
            onClick={() => setSessionRayon(rayonChoisi)}
            style={{ background: COLORS.vert, maxWidth: 320 }}
            className="w-full text-white rounded-lg py-2.5 text-sm font-medium"
          >
            Commencer le scan
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            Ajout rapide
          </div>
          <div className="text-xs opacity-90">
            Rayon : {sessionRayon} · {sessionCount} produit{sessionCount > 1 ? "s" : ""} ajouté{sessionCount > 1 ? "s" : ""}
          </div>
        </div>
        <button onClick={onExit} className="text-white">
          <X size={22} />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        <div style={{ display: draft ? "none" : "block" }}>
          {cameraSupported ? (
            <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
              <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
              <div
                className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
                style={{ borderColor: COLORS.moutarde, height: 70 }}
              />
              {flashNotice && (
                <div
                  style={{ background: "rgba(0,0,0,0.7)" }}
                  className="absolute inset-x-0 bottom-0 text-white text-sm text-center py-2"
                >
                  {flashNotice}
                </div>
              )}
            </div>
          ) : (
            <div
              style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
              className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2"
            >
              <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
              <div>{cameraError || "Le scan caméra n'est pas disponible sur ce navigateur/appareil."}</div>
            </div>
          )}

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Ou saisis le code manuellement
          </div>
          <div className="flex gap-2">
            <input
              value={manualCode}
              onChange={(e) => setManualCode(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
              placeholder="Ex: 3245678901234"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
              OK
            </button>
          </div>
        </div>

        {draft && (
          <div style={{ background: COLORS.card }} className="rounded-2xl p-4 shadow-sm">
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              Code scanné : {draft.reference}
            </div>

            {lookupInProgress && (
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
                Recherche des informations du produit…
              </div>
            )}

            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Nom du produit
            </div>
            <input
              value={draft.nom}
              onChange={(e) => setDraft({ ...draft, nom: e.target.value })}
              placeholder="Nom du produit…"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
              autoFocus
            />


            <div style={{ color: COLORS.ardoise, background: `${COLORS.vert}12` }} className="text-xs rounded-lg px-3 py-2 mb-3">
              Rayon de cette séance : <span style={{ color: COLORS.vert, fontWeight: 600 }}>{sessionRayon}</span>
            </div>

            <div className="flex gap-2">
              <button
                onClick={annulerDraft}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }}
                className="flex-1 border rounded-lg py-2 text-sm font-medium"
              >
                Annuler
              </button>
              <button
                onClick={confirmerAjout}
                disabled={!draft.nom.trim()}
                style={{ background: COLORS.vert, opacity: !draft.nom.trim() ? 0.5 : 1 }}
                className="flex-1 text-white rounded-lg py-2 text-sm font-medium"
              >
                Ajouter et scanner suivant
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

function RepertoireScreen({ me, products, saveProducts, tasks, saveTasks, onExit }) {
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const productsRef = useRef(products);
  const tasksRef = useRef(tasks);
  const [mode, setMode] = useState("rapide"); // "complet" | "rapide"
  const [rayonChoisi, setRayonChoisi] = useState(RAYONS[0]);
  const [session, setSession] = useState(null); // { mode, rayon }
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [manualCode, setManualCode] = useState("");
  const [draft, setDraft] = useState(null);
  const [lookupInProgress, setLookupInProgress] = useState(false);
  const [sessionCount, setSessionCount] = useState(0);
  const [flashNotice, setFlashNotice] = useState("");
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    productsRef.current = products;
  }, [products]);
  useEffect(() => {
    tasksRef.current = tasks;
  }, [tasks]);

  const sessionMode = session ? session.mode : null;

  const handleCode = useCallback(
    async (code) => {
      if (pausedRef.current) return;
      pausedRef.current = true;
      const trimmed = code.trim();
      const existant = productsRef.current.find((p) => p.reference && p.reference.trim() === trimmed);

      if (existant && sessionMode === "rapide") {
        setFlashNotice(
          existant.aCompleter ? `Déjà dans la liste : ${existant.nom} · tâche « Compléter la fiche » ajoutée` : `Déjà dans la liste : ${existant.nom}`
        );
        tacheCompletionSurScan(existant, tasksRef.current, saveTasks);
        setTimeout(() => {
          setFlashNotice("");
          pausedRef.current = false;
        }, 1400);
        return;
      }

      if (existant) {
        setDraft({
          reference: trimmed,
          existantId: existant.id,
          nom: existant.nom || "",
          quantite: existant.quantite || "",
          ddms: (existant.ddms || []).map((d) => ({ ...d })),
        });
        return;
      }

      setLookupInProgress(true);
      setDraft({ reference: trimmed, existantId: null, nom: "", quantite: "", ddms: [] });
      try {
        const res = await fetch(
          `https://world.openfoodfacts.org/api/v2/product/${trimmed}.json?fields=product_name,brands`
        );
        const data = await res.json();
        if (data && data.status === 1 && data.product) {
          const nomTrouve = [data.product.product_name, data.product.brands].filter(Boolean).join(" — ");
          setDraft((d) => (d ? { ...d, nom: nomTrouve || d.nom } : d));
        }
      } catch (e) {
        // recherche indisponible : le nom reste à saisir
      } finally {
        setLookupInProgress(false);
      }
    },
    [sessionMode]
  );

  useEffect(() => {
    if (!session) return;
    let cancelled = false;
    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current, (result) => {
          if (cancelled || pausedRef.current) return;
          if (result) handleCode(result.getText());
        });
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }
    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode, session]);

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
    setManualCode("");
  };

  const annulerDraft = () => {
    setDraft(null);
    pausedRef.current = false;
  };

  const majDdm = (index, champ, valeur) =>
    setDraft((d) => ({ ...d, ddms: d.ddms.map((x, i) => (i === index ? { ...x, [champ]: valeur } : x)) }));

  const confirmer = async () => {
    if (!draft || !draft.nom.trim() || saving) return;
    setSaving(true);
    try {
      const nom = draft.nom.trim();
      const quantite = session.mode === "complet" ? String(draft.quantite || "").trim() : "";
      const ddms = session.mode === "complet" ? draft.ddms.filter((d) => d.date) : [];
      const premiereDdm = ddms.map((d) => d.date).sort()[0] || "";
      const manquants = [];
      if (!quantite) manquants.push("quantité");
      if (ddms.length === 0) manquants.push("DDM");
      const aCompleter = manquants.length > 0;

      let nextProducts;
      if (draft.existantId) {
        nextProducts = products.map((p) => {
          if (p.id !== draft.existantId) return p;
          const rayons = getProductRayons(p);
          const maj = {
            ...p,
            nom,
            quantite,
            ddms,
            aCompleter,
            manquantsFiche: manquants,
            dlc: premiereDdm || p.dlc || "",
            rayons: rayons.includes(session.rayon) ? rayons : [...rayons, session.rayon],
          };
          delete maj.rayon;
          return maj;
        });
      } else {
        nextProducts = [
          ...products,
          {
            id: uid(),
            nom,
            rayons: [session.rayon],
            reference: draft.reference,
            quantite,
            ddms,
            aCompleter,
            manquantsFiche: manquants,
            origine: "",
            allergenes: "",
            description: "",
            dlc: premiereDdm,
            addedBy: me.name,
            history: [],
          },
        ];
      }
      await saveProducts(nextProducts);

      setSessionCount((c) => c + 1);
      setDraft(null);
      pausedRef.current = false;
    } finally {
      setSaving(false);
    }
  };

  const header = (sousTitre) => (
    <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
      <div className="text-white">
        <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
          Création du répertoire
        </div>
        {sousTitre && <div className="text-xs opacity-90">{sousTitre}</div>}
      </div>
      <button onClick={onExit} className="text-white" aria-label="Fermer">
        <X size={22} />
      </button>
    </div>
  );

  if (!session) {
    return (
      <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
        <style>{FONT_IMPORT}</style>
        {header(null)}
        <div className="flex-1 overflow-y-auto p-6">
          <div style={{ maxWidth: 360 }} className="mx-auto">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-3">
              Choisis le mode de saisie
            </div>
            {[
              {
                id: "complet",
                titre: "Mode complet",
                texte: "Scan → nom → quantité → DDM (plusieurs possibles)",
              },
              {
                id: "rapide",
                titre: "Mode rapide",
                texte: "Scan → nom. Les valeurs manquantes (quantité, DDM) seront proposées en tâche quand tu scanneras l'article plus tard.",
              },
            ].map((m) => (
              <button
                key={m.id}
                onClick={() => setMode(m.id)}
                style={{
                  background: mode === m.id ? `${COLORS.vert}14` : COLORS.card,
                  border: mode === m.id ? `2px solid ${COLORS.vert}` : "1px solid #EBEBEB",
                }}
                className="w-full rounded-xl p-4 mb-2 text-left"
              >
                <div style={{ color: COLORS.vert }} className="text-sm font-semibold mb-0.5">
                  {m.titre}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70">
                  {m.texte}
                </div>
              </button>
            ))}

            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mt-4 mb-1">
              Rayon à scanner
            </div>
            <select
              value={rayonChoisi}
              onChange={(e) => setRayonChoisi(e.target.value)}
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-4 text-sm"
            >
              {RAYONS.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
            <button
              onClick={() => setSession({ mode, rayon: rayonChoisi })}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-lg py-2.5 text-sm font-medium"
            >
              Commencer le scan
            </button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      {header(
        `${session.mode === "complet" ? "Complet" : "Rapide"} · ${session.rayon} · ${sessionCount} enregistré${sessionCount > 1 ? "s" : ""}`
      )}

      <div className="flex-1 overflow-y-auto p-4">
        <div style={{ display: draft ? "none" : "block" }}>
          {cameraSupported ? (
            <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
              <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
              <div
                className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
                style={{ borderColor: COLORS.moutarde, height: 70 }}
              />
              {flashNotice && (
                <div style={{ background: "rgba(0,0,0,0.7)" }} className="absolute inset-x-0 bottom-0 text-white text-sm text-center py-2">
                  {flashNotice}
                </div>
              )}
            </div>
          ) : (
            <div style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }} className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2">
              <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
              <div>{cameraError || "Le scan caméra n'est pas disponible sur ce navigateur/appareil."}</div>
            </div>
          )}
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Ou saisis le code manuellement
          </div>
          <div className="flex gap-2">
            <input
              value={manualCode}
              onChange={(e) => setManualCode(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
              placeholder="Ex: 3245678901234"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
              OK
            </button>
          </div>
        </div>

        {draft && (
          <div style={{ background: COLORS.card }} className="rounded-2xl p-4 shadow-sm">
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              Code scanné : {draft.reference}
              {draft.existantId ? " · produit existant (mise à jour)" : ""}
            </div>
            {lookupInProgress && (
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
                Recherche des informations du produit…
              </div>
            )}

            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Nom du produit
            </div>
            <input
              value={draft.nom}
              onChange={(e) => setDraft({ ...draft, nom: e.target.value })}
              placeholder="Nom du produit…"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
              autoFocus
            />

            {session.mode === "complet" ? (
              <>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                  Quantité
                </div>
                <input
                  value={draft.quantite}
                  onChange={(e) => setDraft({ ...draft, quantite: e.target.value })}
                  placeholder="Ex: 12"
                  inputMode="numeric"
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
                />
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                  DDM (une ou plusieurs)
                </div>
                {draft.ddms.map((d, i) => (
                  <div key={i} className="flex gap-2 mb-2 items-center">
                    <input
                      type="date"
                      value={d.date || ""}
                      onChange={(e) => majDdm(i, "date", e.target.value)}
                      style={{ borderColor: `${COLORS.vert}33` }}
                      className="flex-1 border rounded-lg px-2 py-2 text-sm outline-none"
                    />
                    <input
                      value={d.qte || ""}
                      onChange={(e) => majDdm(i, "qte", e.target.value)}
                      placeholder="Qté"
                      inputMode="numeric"
                      style={{ borderColor: `${COLORS.vert}33`, width: 64 }}
                      className="border rounded-lg px-2 py-2 text-sm outline-none"
                    />
                    <button
                      onClick={() => setDraft((x) => ({ ...x, ddms: x.ddms.filter((_, j) => j !== i) }))}
                      aria-label="Retirer cette DDM"
                    >
                      <Trash2 size={15} color={COLORS.tomate} />
                    </button>
                  </div>
                ))}
                <button
                  onClick={() => setDraft((x) => ({ ...x, ddms: [...x.ddms, { date: "", qte: "" }] }))}
                  style={{ borderColor: COLORS.vert, color: COLORS.vert }}
                  className="w-full border-2 border-dashed rounded-lg py-2 text-xs font-medium mb-3 flex items-center justify-center gap-1"
                >
                  <Plus size={13} /> Ajouter une DDM
                </button>
              </>
            ) : (
              <div style={{ color: COLORS.moutarde }} className="text-xs mb-3">
                Quantité et DDM seront à compléter : une tâche « Compléter la fiche » sera créée quand tu scanneras cet article.
              </div>
            )}

            <div style={{ color: COLORS.ardoise, background: `${COLORS.vert}12` }} className="text-xs rounded-lg px-3 py-2 mb-3">
              Rayon : <span style={{ color: COLORS.vert, fontWeight: 600 }}>{session.rayon}</span>
            </div>

            <div className="flex gap-2">
              <button
                onClick={annulerDraft}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }}
                className="flex-1 border rounded-lg py-2 text-sm font-medium"
              >
                Annuler
              </button>
              <button
                onClick={confirmer}
                disabled={!draft.nom.trim() || saving}
                style={{ background: COLORS.vert, opacity: !draft.nom.trim() || saving ? 0.5 : 1 }}
                className="flex-1 text-white rounded-lg py-2 text-sm font-medium"
              >
                {saving ? "Enregistrement…" : "Valider et scanner suivant"}
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

function InventoryScanScreen({ me, products, session, saveInventaires, inventaires, onExit, setTab }) {
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [detectedCode, setDetectedCode] = useState(null);
  const [matchedProduct, setMatchedProduct] = useState(null);
  const [quantity, setQuantity] = useState("");
  const [manualCode, setManualCode] = useState("");

  const produitsConcernes =
    session.rayon === "Tous" ? products : products.filter((p) => getProductRayons(p).includes(session.rayon));
  const compte = Object.values(session.counts || {}).filter((v) => v !== undefined && v !== "").length;

  const handleCode = useCallback(
    (code) => {
      if (pausedRef.current) return;
      pausedRef.current = true;
      const trimmed = code.trim();
      const match = products.find((p) => p.reference && p.reference.trim() === trimmed);
      setDetectedCode(trimmed);
      setMatchedProduct(match || null);
      setQuantity(match ? String(session.counts?.[match.id] ?? "") : "");
    },
    [products, session]
  );

  useEffect(() => {
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current,
          (result, err) => {
            if (cancelled || pausedRef.current) return;
            if (result) {
              handleCode(result.getText());
            }
          }
        );
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }

    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode]);

  const reprendreLeScan = () => {
    setDetectedCode(null);
    setMatchedProduct(null);
    setQuantity("");
    setManualCode("");
    pausedRef.current = false;
  };

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
  };

  const validerQuantite = async () => {
    if (!matchedProduct) return;
    const next = inventaires.map((iv) =>
      iv.id === session.id ? { ...iv, counts: { ...iv.counts, [matchedProduct.id]: quantity } } : iv
    );
    await saveInventaires(next);
    reprendreLeScan();
  };

  const terminer = async () => {
    const dateFin = new Date().toISOString();
    const terminedSession = { ...session, status: "terminé", dateFin };
    const next = inventaires.map((iv) => (iv.id === session.id ? terminedSession : iv));
    await saveInventaires(next);
    try {
      printInventoryPDF(terminedSession, products);
    } catch (e) {
      // impression indisponible, on continue sans bloquer
    }
    try {
      downloadInventoryExcel(terminedSession, products);
    } catch (e) {
      // export indisponible, on continue sans bloquer
    }
    if (setTab) setTab("accueil");
    onExit();
  };

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vert }} className="text-white px-4 pt-4 pb-3 shrink-0">
        <div className="flex items-center justify-between mb-1">
          <button onClick={onExit} className="flex items-center gap-1 text-sm opacity-90">
            <ChevronLeft size={18} /> Quitter
          </button>
          <button onClick={terminer} style={{ background: COLORS.moutarde }} className="text-xs font-medium rounded-lg px-3 py-1.5">
            Terminer l'inventaire
          </button>
        </div>
        <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-xl flex items-center gap-2">
          <ClipboardList size={18} /> {session.rayon}
        </div>
        <div className="text-xs opacity-80 mt-0.5">
          {compte} / {produitsConcernes.length} produits comptés
        </div>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        {cameraSupported ? (
          <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-4">
            <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
            {!matchedProduct && detectedCode === null && (
              <div
                className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
                style={{ borderColor: COLORS.moutarde, height: 70 }}
              />
            )}
          </div>
        ) : (
          <div
            style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
            className="rounded-lg p-3 mb-4 text-xs flex items-start gap-2"
          >
            <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
            <div>{cameraError || "Le scan caméra n'est pas disponible sur cet appareil. Saisis les codes manuellement ci-dessous."}</div>
          </div>
        )}

        {detectedCode !== null && matchedProduct && (
          <Etiquette accent={COLORS.vert} className="p-4 mb-4">
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Produit scanné
            </div>
            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-xl mb-3">
              {matchedProduct.nom}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Quantité comptée
            </div>
            <div className="flex gap-2">
              <input
                type="number"
                inputMode="numeric"
                autoFocus
                value={quantity}
                onChange={(e) => setQuantity(e.target.value)}
                onKeyDown={(e) => e.key === "Enter" && validerQuantite()}
                placeholder="0"
                style={{ borderColor: `${COLORS.vert}33` }}
                className="flex-1 border rounded-lg px-3 py-2 text-lg text-center outline-none"
              />
              <button onClick={validerQuantite} style={{ background: COLORS.vert }} className="text-white rounded-lg px-5 text-sm font-medium">
                Valider
              </button>
            </div>
          </Etiquette>
        )}

        {detectedCode !== null && !matchedProduct && (
          <div
            style={{ background: `${COLORS.tomate}18`, borderLeft: `3px solid ${COLORS.tomate}` }}
            className="rounded-lg p-3 mb-4"
          >
            <div style={{ color: COLORS.ardoise }} className="text-sm mb-2">
              Aucune fiche produit pour le code <span className="font-mono">{detectedCode}</span>.
            </div>
            <button onClick={reprendreLeScan} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 py-1.5 text-xs font-medium">
              Réessayer
            </button>
          </div>
        )}

        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
          Ou saisis le code manuellement
        </div>
        <div className="flex gap-2 mb-4">
          <input
            value={manualCode}
            onChange={(e) => setManualCode(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
            placeholder="Ex: 3245678901234"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
          />
          <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
            OK
          </button>
        </div>
      </div>
    </div>
  );
}

const ANTIVOL_MESSAGE = "Article antivol : à surveiller, ne pas laisser sans protection.";

function produitAAlerte(p) {
  return !!(p && (p.antivol || (p.alerte && p.alerte.active && p.alerte.message)));
}

function produitAMessageAlerte(p) {
  return !!(p && p.alerte && p.alerte.active && p.alerte.message);
}

function ProductAlertPopup({ product, onClose }) {
  if (!produitAAlerte(product)) return null;
  return (
    <div
      className="fixed inset-0 flex items-center justify-center z-50 p-4"
      style={{ background: "rgba(38,36,33,0.65)" }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 380 }}
        className="w-full p-6 shadow-2xl text-center"
      >
        <AlertTriangle size={32} color={COLORS.tomate} className="mx-auto mb-3" />
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.tomate }} className="text-lg font-bold mb-2">
          Alerte produit
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-2">
          {product.nom}
        </div>
        {product.antivol && (
          <div style={{ background: COLORS.tomate }} className="rounded-lg p-3 mb-3 text-white text-sm font-bold flex items-center justify-center gap-2">
            <Lock size={16} /> ANTIVOL — {ANTIVOL_MESSAGE}
          </div>
        )}
        {produitAMessageAlerte(product) && (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-80 mb-5">
            {product.alerte.message}
          </div>
        )}
        {!produitAMessageAlerte(product) && <div className="mb-2" />}
        <button onClick={onClose} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium">
          J'ai compris
        </button>
      </div>
    </div>
  );
}

function ProduitsTab({ me, products, saveProducts, inventaires, saveInventaires, onEnterInventoryMode, adminCode, tasks, saveTasks, setTab, wines, saveWines, onOpenQuickAdd, onOpenRepertoire, onOpenCasse, onOpenDdm }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [selectedId, setSelectedId] = useState(null);
  const [search, setSearch] = useState("");
  const [rayonFilter, setRayonFilter] = useState("Tous");
  const [showScan, setShowScan] = useState(false);
  const [scanNotice, setScanNotice] = useState("");
  const [showInventaire, setShowInventaire] = useState(false);
  const [showHistory, setShowHistory] = useState(false);
  const [etiquetteNotice, setEtiquetteNotice] = useState("");
  const [myCaveNotice, setMyCaveNotice] = useState("");
  const [alertProduct, setAlertProduct] = useState(null);
  const [alertEditing, setAlertEditing] = useState(false);
  const [alertMessageDraft, setAlertMessageDraft] = useState("");
  const [alertCodeInput, setAlertCodeInput] = useState("");
  const [alertAntivolDraft, setAlertAntivolDraft] = useState(false);
  const [alertError, setAlertError] = useState("");
  const [form, setForm] = useState({
    nom: "",
    rayons: [RAYONS[0]],
    reference: "",
    origine: "",
    allergenes: "",
    description: "",
    dlc: "",
  });

  const resetForm = () =>
    setForm({ nom: "", rayons: [RAYONS[0]], reference: "", origine: "", allergenes: "", description: "", dlc: "" });

  const toggleFormRayon = (r) => {
    setForm((f) => ({
      ...f,
      rayons: f.rayons.includes(r) ? f.rayons.filter((x) => x !== r) : [...f.rayons, r],
    }));
  };

  const handleScanDetected = useCallback(
    async (code) => {
      setShowScan(false);
      const trimmed = code.trim();
      const match = products.find((p) => p.reference && p.reference.trim() === trimmed);
      if (match) {
        setScanNotice("");
        setSelectedId(match.id);
        tacheCompletionSurScan(match, tasks, saveTasks);
        if (produitAAlerte(match)) {
          setAlertProduct(match);
        }
        return;
      }

      resetForm();
      setEditingId(null);
      setForm((f) => ({ ...f, reference: trimmed }));
      setShowForm(true);
      setScanNotice("Recherche des informations du produit…");

      try {
        const res = await fetch(
          `https://world.openfoodfacts.org/api/v2/product/${trimmed}.json?fields=product_name,brands,quantity,allergens_tags`
        );
        const data = await res.json();
        if (data && data.status === 1 && data.product) {
          const p = data.product;
          const nomTrouve = [p.product_name, p.brands].filter(Boolean).join(" — ");
          const allergenesTrouves = (p.allergens_tags || [])
            .map((a) => a.replace("en:", ""))
            .join(", ");
          setForm((f) => ({
            ...f,
            nom: nomTrouve || f.nom,
            allergenes: allergenesTrouves || f.allergenes,
            description: p.quantity ? `Format : ${p.quantity}` : f.description,
          }));
          setScanNotice("Infos trouvées automatiquement — vérifie et complète (rayon…).");
        } else {
          setScanNotice("Produit non reconnu dans la base publique — renseigne les infos manuellement.");
        }
      } catch (e) {
        setScanNotice("Impossible de récupérer les infos automatiquement — renseigne-les manuellement.");
      }
    },
    [products, tasks, saveTasks]
  );

  const openNewForm = () => {
    resetForm();
    setEditingId(null);
    setShowScan(true);
  };

  const openEditForm = (product) => {
    setForm({
      nom: product.nom,
      rayons: getProductRayons(product),
      reference: product.reference,
      origine: product.origine,
      allergenes: product.allergenes,
      description: product.description,
      dlc: product.dlc || "",
    });
    setEditingId(product.id);
    setSelectedId(null);
    setShowForm(true);
  };

  const CHAMPS_LABELS = {
    nom: "Nom",
    reference: "Référence",
    origine: "Origine",
    allergenes: "Allergènes",
    description: "Description",
    dlc: "DLC",
  };

  const ajouterDansMyCaveSiBesoin = async (produit) => {
    if (!getProductRayons(produit).includes("Cave")) return false;
    const dejaLie = wines.some((w) => w.produitId === produit.id);
    if (dejaLie) return false;
    const nouveauVin = {
      id: uid(),
      nom: produit.nom,
      couleur: "Rouge",
      region: "Provence",
      origine: produit.origine || "",
      cepage: "",
      prix: "",
      conseil: produit.description || "",
      addedBy: me.name,
      produitId: produit.id,
    };
    await saveWines([...wines, nouveauVin]);
    return true;
  };

  const saveProduct = async () => {
    if (!form.nom.trim() || form.rayons.length === 0) return;

    if (editingId) {
      const next = products.map((p) => {
        if (p.id !== editingId) return p;
        const updated = {
          ...p,
          nom: form.nom.trim(),
          rayons: form.rayons,
          reference: form.reference.trim(),
          origine: form.origine.trim(),
          allergenes: form.allergenes.trim(),
          description: form.description.trim(),
          dlc: form.dlc || "",
        };
        delete updated.rayon;
        const changes = Object.keys(CHAMPS_LABELS)
          .filter((champ) => (p[champ] || "") !== (updated[champ] || ""))
          .map((champ) => ({ champ: CHAMPS_LABELS[champ], avant: p[champ] || "—", apres: updated[champ] || "—" }));
        const oldRayons = getProductRayons(p).join(", ");
        const newRayons = form.rayons.join(", ");
        if (oldRayons !== newRayons) {
          changes.push({ champ: "Rayons", avant: oldRayons || "—", apres: newRayons || "—" });
        }
        if (changes.length > 0) {
          updated.history = [...(p.history || []), { date: new Date().toISOString(), author: me.name, changes }];
        }
        return updated;
      });
      await saveProducts(next);
      const updatedProduit = next.find((p) => p.id === editingId);
      if (updatedProduit) await ajouterDansMyCaveSiBesoin(updatedProduit);
    } else {
      const product = {
        id: uid(),
        nom: form.nom.trim(),
        rayons: form.rayons,
        reference: form.reference.trim(),
        origine: form.origine.trim(),
        allergenes: form.allergenes.trim(),
        description: form.description.trim(),
        dlc: form.dlc || "",
        addedBy: me.name,
        history: [],
      };
      await saveProducts([...products, product]);
      await ajouterDansMyCaveSiBesoin(product);
    }
    resetForm();
    setEditingId(null);
    setShowForm(false);
  };

  const removeProduct = async (id) => {
    await saveProducts(products.filter((p) => p.id !== id));
    if (selectedId === id) setSelectedId(null);
  };

  const demanderImpressionEtiquette = async (product) => {
    const rayonsProduit = getProductRayons(product);
    const nouvelleTache = {
      id: uid(),
      rayon: rayonsProduit[0] || RAYONS[0],
      label: `Imprimer étiquette : ${product.nom}`,
      type: "occasionnelle",
      date: todayKey(),
      heure: null,
      assignedTo: [],
      etiquetteProduitId: product.id,
      createdAt: new Date().toISOString(),
    };
    await saveTasks([...tasks, nouvelleTache]);
    setEtiquetteNotice("Demande ajoutée dans les tâches.");
    setTimeout(() => setEtiquetteNotice(""), 3000);
  };

  const ouvrirEditionAlerte = (product) => {
    setAlertMessageDraft(product.alerte && product.alerte.message ? product.alerte.message : "");
    setAlertAntivolDraft(!!product.antivol);
    setAlertCodeInput("");
    setAlertError("");
    setAlertEditing(true);
  };

  const enregistrerAlerte = async (product) => {
    if (!adminCode) {
      setAlertError("Aucun code chef n'a encore été généré. Demande au chef de le générer depuis son profil.");
      return;
    }
    if (alertCodeInput.trim() !== adminCode) {
      setAlertError("Code chef incorrect.");
      return;
    }
    const message = alertMessageDraft.trim();
    const next = products.map((p) =>
      p.id === product.id ? { ...p, alerte: { active: !!message, message }, antivol: alertAntivolDraft } : p
    );
    await saveProducts(next);
    setAlertEditing(false);
  };

  const supprimerAlerte = async (product) => {
    if (!adminCode) {
      setAlertError("Aucun code chef n'a encore été généré. Demande au chef de le générer depuis son profil.");
      return;
    }
    if (alertCodeInput.trim() !== adminCode) {
      setAlertError("Code chef incorrect.");
      return;
    }
    const next = products.map((p) => (p.id === product.id ? { ...p, alerte: { active: false, message: "" }, antivol: false } : p));
    await saveProducts(next);
    setAlertEditing(false);
  };

  const filtered = products
    .filter((p) => rayonFilter === "Tous" || getProductRayons(p).includes(rayonFilter))
    .filter((p) => {
      return produitCorrespond(p, search);
    })
    .sort((a, b) => (a.nom || "").localeCompare(b.nom || ""));

  const selected = products.find((p) => p.id === selectedId);

  const today = todayKey();
  const dlcAlertes = products.filter((p) => p.dlc && joursRestants(p.dlc, today) <= 3);

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        {products.length} produit{products.length > 1 ? "s" : ""} référencé{products.length > 1 ? "s" : ""}
      </div>

      {dlcAlertes.length > 0 && (
        <div
          style={{ background: `${COLORS.tomate}18`, borderLeft: `3px solid ${COLORS.tomate}` }}
          className="rounded-lg px-3 py-2 mb-3"
        >
          <div style={{ color: COLORS.tomate }} className="text-xs font-semibold flex items-center gap-1.5 mb-1">
            <AlertTriangle size={13} /> DLC à surveiller
          </div>
          {dlcAlertes.map((p) => {
            const j = joursRestants(p.dlc, today);
            return (
              <div key={p.id} style={{ color: COLORS.ardoise }} className="text-xs">
                {p.nom} — {j < 0 ? "DLC dépassée" : j === 0 ? "DLC aujourd'hui" : `DLC dans ${j} jour${j > 1 ? "s" : ""}`}
              </div>
            );
          })}
        </div>
      )}

      {scanNotice && (
        <div
          style={{ background: `${COLORS.moutarde}18`, borderLeft: `3px solid ${COLORS.moutarde}` }}
          className="rounded-lg px-3 py-2 mb-3 flex items-start justify-between gap-2"
        >
          <div style={{ color: COLORS.ardoise }} className="text-xs">
            {scanNotice}
          </div>
          <button onClick={() => setScanNotice("")} className="shrink-0">
            <X size={13} color={COLORS.ardoise} />
          </button>
        </div>
      )}

      <div className="flex gap-2 mb-2">
        <div className="relative flex-1">
          <Search size={14} style={{ position: "absolute", left: 10, top: 10 }} color={COLORS.ardoise} className="opacity-40" />
          <input
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Rechercher un produit, une référence, une origine…"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg pl-8 pr-3 py-2 text-sm outline-none"
          />
        </div>
        <button
          onClick={() => setShowScan(true)}
          style={{ background: COLORS.vert }}
          className="text-white rounded-lg px-3 flex items-center justify-center shrink-0"
          aria-label="Scanner un code-barres"
        >
          <ScanLine size={18} />
        </button>
      </div>

      <select
        value={rayonFilter}
        onChange={(e) => setRayonFilter(e.target.value)}
        style={{ borderColor: `${COLORS.vert}33` }}
        className="w-full border rounded-lg px-2 py-1.5 text-xs mb-3"
      >
        <option value="Tous">Tous les rayons</option>
        {RAYONS.map((r) => (
          <option key={r} value={r}>
            {r}
          </option>
        ))}
      </select>

      <div className="flex gap-2 mb-3">
        <button
          onClick={() => setShowInventaire(true)}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="flex-1 border-2 rounded-lg py-2 flex items-center justify-center gap-2 text-sm font-medium"
        >
          <ClipboardList size={16} /> Initier un inventaire
        </button>
        <button
          onClick={onOpenQuickAdd}
          style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
          className="flex-1 border-2 rounded-lg py-2 flex items-center justify-center gap-2 text-sm font-medium"
        >
          <ScanLine size={16} /> Ajout rapide
        </button>
      </div>
      <button
        onClick={onOpenRepertoire}
        style={{ background: COLORS.vert }}
        className="w-full text-white rounded-lg py-2.5 mb-3 flex items-center justify-center gap-2 text-sm font-medium"
      >
        <Barcode size={16} /> Création du répertoire (scan des rayons)
      </button>
      <button
        onClick={onOpenDdm}
        style={{ background: COLORS.moutarde, color: COLORS.ardoise }}
        className="w-full rounded-lg py-2.5 mb-3 flex items-center justify-center gap-2 text-sm font-medium"
      >
        <Clock size={16} /> Contrôle des DDM
      </button>
      <button
        onClick={onOpenCasse}
        style={{ background: COLORS.tomate }}
        className="w-full text-white rounded-lg py-2.5 mb-3 flex items-center justify-center gap-2 text-sm font-medium"
      >
        <Trash2 size={16} /> Casse, retrait et stock
      </button>

      {filtered.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-3">
          Aucun produit trouvé
        </div>
      )}

      {filtered.map((p) => (
        <Etiquette
          key={p.id}
          accent={COLORS.vert}
          className="mb-2 p-3"
          style={{ cursor: "pointer" }}
        >
          <div onClick={() => setSelectedId(p.id)} className="flex items-start justify-between gap-2">
            <div className="flex-1 min-w-0">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold truncate">
                {p.nom}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 flex items-center gap-2 flex-wrap mt-0.5">
                {getProductRayons(p).map((r) => (
                  <span
                    key={r}
                    style={{ background: `${COLORS.vert}18`, color: COLORS.vert }}
                    className="px-1.5 py-0.5 rounded text-[10px] font-medium"
                  >
                    {r}
                  </span>
                ))}
                {p.reference && (
                  <span className="flex items-center gap-1">
                    <Barcode size={11} /> {p.reference}
                  </span>
                )}
                {p.antivol && (
                  <span style={{ color: COLORS.tomate }} className="flex items-center gap-1 font-semibold">
                    <Lock size={11} /> Antivol
                  </span>
                )}
              </div>
            </div>
          </div>
        </Etiquette>
      ))}

      <button
        onClick={openNewForm}
        style={{ borderColor: COLORS.vert, color: COLORS.vert }}
        className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mt-2"
      >
        <Plus size={16} /> Ajouter un produit
      </button>

      {showForm && (
        <div
          className="fixed inset-0 flex items-center justify-center z-20 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => {
            setShowForm(false);
            setEditingId(null);
          }}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440 }}
            className="w-full p-6 max-h-[85vh] overflow-y-auto shadow-2xl"
          >
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              {editingId ? "Modifier le produit" : "Nouveau produit"}
            </div>
            <button
              onClick={() => {
                setShowForm(false);
                setEditingId(null);
              }}
            >
              <X size={16} />
            </button>
          </div>

          <input
            value={form.nom}
            onChange={(e) => setForm({ ...form, nom: e.target.value })}
            placeholder="Nom du produit"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Rayons (sélection multiple)
          </div>
          <div className="flex flex-wrap gap-1.5 mb-2">
            {RAYONS.map((r) => (
              <button
                key={r}
                type="button"
                onClick={() => toggleFormRayon(r)}
                style={{
                  background: form.rayons.includes(r) ? COLORS.vert : "transparent",
                  color: form.rayons.includes(r) ? "#fff" : COLORS.ardoise,
                  borderColor: `${COLORS.vert}55`,
                }}
                className="border rounded-full px-2.5 py-1 text-xs"
              >
                {r}
              </button>
            ))}
          </div>
          {form.rayons.length === 0 && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-2">
              Choisis au moins un rayon.
            </div>
          )}

          <div className="flex gap-2 mb-2">
            <input
              value={form.reference}
              onChange={(e) => setForm({ ...form, reference: e.target.value })}
              placeholder="Référence / code-barres"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
          </div>

          <input
            value={form.origine}
            onChange={(e) => setForm({ ...form, origine: e.target.value })}
            placeholder="Origine / provenance (optionnel)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <input
            value={form.allergenes}
            onChange={(e) => setForm({ ...form, allergenes: e.target.value })}
            placeholder="Allergènes (optionnel)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            DLC (optionnel)
          </div>
          <input
            type="date"
            value={form.dlc}
            onChange={(e) => setForm({ ...form, dlc: e.target.value })}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
          />

          <textarea
            value={form.description}
            onChange={(e) => setForm({ ...form, description: e.target.value })}
            placeholder="Description / conseil de vente…"
            rows={2}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none resize-none"
          />

          <button onClick={saveProduct} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            {editingId ? "Enregistrer les modifications" : "Ajouter le produit"}
          </button>
        
        </div>
        </div>
      )}


      {selected && (
        <div
          className="fixed inset-0 flex items-center justify-center z-20 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => setSelectedId(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440 }}
            className="w-full p-6 max-h-[85vh] overflow-y-auto shadow-2xl"
          >
            <div className="flex items-start justify-between mb-1">
              <div className="flex flex-wrap gap-1">
                {getProductRayons(selected).map((r) => (
                  <div
                    key={r}
                    style={{ background: `${COLORS.vert}18`, color: COLORS.vert }}
                    className="px-2 py-0.5 rounded text-xs font-medium"
                  >
                    {r}
                  </div>
                ))}
              </div>
              <button onClick={() => setSelectedId(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>

            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl mb-3">
              {selected.nom}
            </div>

            {selected.reference && (
              <div className="flex items-start gap-2 mb-2">
                <Barcode size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Référence
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm">
                    {selected.reference}
                  </div>
                </div>
              </div>
            )}

            {selected.origine && (
              <div className="flex items-start gap-2 mb-2">
                <MapPin size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Origine
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm">
                    {selected.origine}
                  </div>
                </div>
              </div>
            )}

            {selected.allergenes && (
              <div className="flex items-start gap-2 mb-2">
                <AlertTriangle size={14} style={{ color: COLORS.tomate }} className="mt-0.5 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Allergènes
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm">
                    {selected.allergenes}
                  </div>
                </div>
              </div>
            )}

            {selected.dlc && (
              <div className="flex items-start gap-2 mb-2">
                <Clock size={14} style={{ color: joursRestants(selected.dlc, today) <= 3 ? COLORS.tomate : COLORS.ardoise }} className="mt-0.5 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    DLC
                  </div>
                  <div style={{ color: joursRestants(selected.dlc, today) <= 3 ? COLORS.tomate : COLORS.ardoise }} className="text-sm font-medium">
                    {selected.dlc}
                  </div>
                </div>
              </div>
            )}

            {selected.description && (
              <div className="flex items-start gap-2 mb-4 mt-3">
                <Tag size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-0.5">
                    Description
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm leading-relaxed">
                    {selected.description}
                  </div>
                </div>
              </div>
            )}

            {selected.history && selected.history.length > 0 && (
              <div className="mb-3">
                <button
                  onClick={() => setShowHistory(!showHistory)}
                  style={{ color: COLORS.vert }}
                  className="text-xs font-medium flex items-center gap-1"
                >
                  <History size={12} /> {showHistory ? "Masquer" : "Voir"} l'historique des modifications ({selected.history.length})
                </button>
                {showHistory && (
                  <div className="mt-2 space-y-2">
                    {[...selected.history].reverse().map((h, i) => (
                      <div key={i} style={{ background: "#F7F7F7", borderRadius: 10 }} className="p-2">
                        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                          {h.author} · {new Date(h.date).toLocaleString("fr-FR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })}
                        </div>
                        {h.changes.map((c, j) => (
                          <div key={j} style={{ color: COLORS.ardoise }} className="text-xs">
                            <span className="font-medium">{c.champ}</span> : {c.avant} → {c.apres}
                          </div>
                        ))}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {getProductRayons(selected).includes("Cave") && !wines.some((w) => w.produitId === selected.id) && (
              <button
                onClick={async () => {
                  const ajoute = await ajouterDansMyCaveSiBesoin(selected);
                  setMyCaveNotice(ajoute ? "Ajouté à MyCave." : "Déjà présent dans MyCave.");
                  setTimeout(() => setMyCaveNotice(""), 3000);
                }}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                className="w-full border rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2 mb-2"
              >
                <Wine size={14} /> Ajouter à MyCave
              </button>
            )}
            {myCaveNotice && (
              <div style={{ color: COLORS.vertClair }} className="text-xs text-center mb-2">
                {myCaveNotice}
              </div>
            )}

            <button
              onClick={() => demanderImpressionEtiquette(selected)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="w-full border rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2 mb-2"
            >
              <Tags size={14} /> Demander l'impression de l'étiquette
            </button>
            {etiquetteNotice && (
              <div style={{ color: COLORS.vertClair }} className="text-xs text-center mb-2">
                {etiquetteNotice}
              </div>
            )}

            {selected.antivol && !alertEditing && (
              <div
                style={{ background: COLORS.tomate, color: "#fff" }}
                className="rounded-lg p-3 mb-2 flex items-center gap-2 text-xs font-bold"
              >
                <Lock size={14} className="shrink-0" /> ANTIVOL — {ANTIVOL_MESSAGE}
              </div>
            )}

            {selected.alerte && selected.alerte.active && selected.alerte.message && !alertEditing && (
              <div
                style={{ background: `${COLORS.tomate}12`, color: COLORS.ardoise }}
                className="rounded-lg p-3 mb-2 flex items-start gap-2"
              >
                <AlertTriangle size={14} color={COLORS.tomate} className="mt-0.5 shrink-0" />
                <div className="text-xs">{selected.alerte.message}</div>
              </div>
            )}

            {!alertEditing ? (
              <button
                onClick={() => ouvrirEditionAlerte(selected)}
                style={{ borderColor: `${COLORS.tomate}55`, color: COLORS.tomate }}
                className="w-full border rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2 mb-2"
              >
                <AlertTriangle size={14} /> {produitAAlerte(selected) ? "Modifier l'alerte / antivol" : "Définir une alerte / antivol"}
              </button>
            ) : (
              <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-lg p-3 mb-2">
                <button
                  onClick={() => setAlertAntivolDraft(!alertAntivolDraft)}
                  style={{
                    background: alertAntivolDraft ? COLORS.tomate : "transparent",
                    color: alertAntivolDraft ? "#fff" : COLORS.ardoise,
                    borderColor: `${COLORS.tomate}77`,
                  }}
                  className="w-full border rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2 mb-2"
                >
                  <Lock size={14} /> {alertAntivolDraft ? "Article antivol ✓" : "Marquer comme article antivol"}
                </button>
                <textarea
                  value={alertMessageDraft}
                  onChange={(e) => setAlertMessageDraft(e.target.value)}
                  placeholder="Message d'alerte (facultatif, ex: Vérifier la DLC à chaque livraison)"
                  rows={2}
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none resize-none"
                />
                <input
                  value={alertCodeInput}
                  onChange={(e) => setAlertCodeInput(e.target.value)}
                  placeholder="Code chef pour confirmer"
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
                />
                {alertError && (
                  <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
                    <AlertTriangle size={12} /> {alertError}
                  </div>
                )}
                <div className="flex gap-2">
                  {produitAAlerte(selected) && (
                    <button
                      onClick={() => supprimerAlerte(selected)}
                      style={{ borderColor: `${COLORS.tomate}55`, color: COLORS.tomate }}
                      className="flex-1 border rounded-lg py-2 text-xs font-medium"
                    >
                      Retirer
                    </button>
                  )}
                  <button
                    onClick={() => setAlertEditing(false)}
                    style={{ color: COLORS.ardoise }}
                    className="flex-1 border rounded-lg py-2 text-xs font-medium opacity-60"
                  >
                    Annuler
                  </button>
                  <button
                    onClick={() => enregistrerAlerte(selected)}
                    style={{ background: COLORS.tomate }}
                    className="flex-1 text-white rounded-lg py-2 text-xs font-medium"
                  >
                    Enregistrer
                  </button>
                </div>
              </div>
            )}

            <div className="flex gap-2 mt-2">
              <button
                onClick={() => openEditForm(selected)}
                style={{ borderColor: COLORS.vert, color: COLORS.vert }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Pencil size={14} /> Modifier
              </button>
              <button
                onClick={() => removeProduct(selected.id)}
                style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Trash2 size={14} /> Retirer
              </button>
            </div>
          </div>
        </div>
      )}

      {showScan && <ScanModal onDetected={handleScanDetected} onClose={() => setShowScan(false)} />}
      {showInventaire && (
        <InventaireSetupModal
          me={me}
          products={products}
          inventaires={inventaires}
          saveInventaires={saveInventaires}
          adminCode={adminCode}
          onEnter={() => {
            setShowInventaire(false);
            onEnterInventoryMode();
          }}
          onClose={() => setShowInventaire(false)}
          setTab={setTab}
        />
      )}

      {!showForm && (
        <button
          onClick={openNewForm}
          style={{ background: COLORS.vert, boxShadow: "0 4px 14px rgba(255,56,92,0.4)" }}
          className="fixed bottom-24 right-5 z-30 w-14 h-14 rounded-full flex items-center justify-center text-white"
          aria-label="Ajouter un produit"
        >
          <Plus size={26} />
        </button>
      )}

      {alertProduct && <ProductAlertPopup product={alertProduct} onClose={() => setAlertProduct(null)} />}
    </div>
  );
}



const COULEURS_VIN = ["Rouge", "Blanc", "Gris", "Rosé"];

const REGIONS_VIN = [
  "Provence",
  "Vallée du Rhône",
  "Bordeaux",
  "Bourgogne",
  "Val de Loire",
  "Champagne",
  "Alsace",
  "Beaujolais",
  "Languedoc",
  "Sud-Ouest",
  "Jura / Savoie",
  "Corse",
  "Autre",
];

const COULEUR_ACCENT = {
  Rouge: "#7A2333",
  Blanc: "#C9A227",
  Gris: "#9A9186",
  Rosé: "#D98098",
};

function CaveTab({ me, wines, saveWines }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [selectedId, setSelectedId] = useState(null);
  const [search, setSearch] = useState("");
  const [couleurFilter, setCouleurFilter] = useState("Toutes");
  const [regionFilter, setRegionFilter] = useState("Toutes");
  const [sortBy, setSortBy] = useState("nom");
  const [infoCepage, setInfoCepage] = useState(null);
  const [infoAppellation, setInfoAppellation] = useState(null);
  const [form, setForm] = useState({
    nom: "",
    couleur: "Rouge",
    region: REGIONS_VIN[0],
    origine: "",
    cepage: "",
    prix: "",
    conseil: "",
  });

  const resetForm = () =>
    setForm({ nom: "", couleur: "Rouge", region: REGIONS_VIN[0], origine: "", cepage: "", prix: "", conseil: "" });

  const openNewForm = () => {
    resetForm();
    setEditingId(null);
    setShowForm(true);
  };

  const openEditForm = (wine) => {
    setForm({
      nom: wine.nom,
      couleur: wine.couleur,
      region: wine.region || REGIONS_VIN[0],
      origine: wine.origine,
      cepage: wine.cepage,
      prix: wine.prix,
      conseil: wine.conseil,
    });
    setEditingId(wine.id);
    setSelectedId(null);
    setShowForm(true);
  };

  const saveWine = async () => {
    if (!form.nom.trim()) return;
    if (editingId) {
      const next = wines.map((w) =>
        w.id === editingId
          ? {
              ...w,
              nom: form.nom.trim(),
              couleur: form.couleur,
              region: form.region,
              origine: form.origine.trim(),
              cepage: form.cepage.trim(),
              prix: form.prix.trim(),
              conseil: form.conseil.trim(),
            }
          : w
      );
      await saveWines(next);
    } else {
      const wine = {
        id: uid(),
        nom: form.nom.trim(),
        couleur: form.couleur,
        region: form.region,
        origine: form.origine.trim(),
        cepage: form.cepage.trim(),
        prix: form.prix.trim(),
        conseil: form.conseil.trim(),
        addedBy: me.name,
      };
      await saveWines([...wines, wine]);
    }
    resetForm();
    setEditingId(null);
    setShowForm(false);
  };

  const removeWine = async (id) => {
    await saveWines(wines.filter((w) => w.id !== id));
    if (selectedId === id) setSelectedId(null);
  };

  const filtered = wines
    .filter((w) => couleurFilter === "Toutes" || w.couleur === couleurFilter)
    .filter((w) => regionFilter === "Toutes" || w.region === regionFilter)
    .filter((w) => {
      const q = search.trim().toLowerCase();
      if (!q) return true;
      return (
        w.nom.toLowerCase().includes(q) ||
        w.origine.toLowerCase().includes(q) ||
        w.cepage.toLowerCase().includes(q) ||
        (w.region || "").toLowerCase().includes(q)
      );
    })
    .sort((a, b) =>
      sortBy === "region"
        ? (a.region || "").localeCompare(b.region || "") || a.nom.localeCompare(b.nom)
        : a.nom.localeCompare(b.nom)
    );

  const selected = wines.find((w) => w.id === selectedId);

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        {wines.length} vin{wines.length > 1 ? "s" : ""} dans la cave
      </div>

      <div className="relative mb-2">
        <Search size={14} style={{ position: "absolute", left: 10, top: 10 }} color={COLORS.ardoise} className="opacity-40" />
        <input
          value={search}
          onChange={(e) => setSearch(e.target.value)}
          placeholder="Rechercher un vin, une origine, un cépage…"
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg pl-8 pr-3 py-2 text-sm outline-none"
        />
      </div>

      <div className="flex flex-wrap gap-1.5 mb-3">
        {["Toutes", ...COULEURS_VIN].map((c) => (
          <button
            key={c}
            onClick={() => setCouleurFilter(c)}
            style={{
              background: couleurFilter === c ? COLORS.vert : "transparent",
              color: couleurFilter === c ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.vert}55`,
            }}
            className="border rounded-full px-3 py-1 text-xs font-medium"
          >
            {c}
          </button>
        ))}
      </div>

      <div className="flex gap-2 mb-3">
        <select
          value={regionFilter}
          onChange={(e) => setRegionFilter(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
        >
          <option value="Toutes">Toutes les régions</option>
          {REGIONS_VIN.map((r) => (
            <option key={r} value={r}>
              {r}
            </option>
          ))}
        </select>
        <select
          value={sortBy}
          onChange={(e) => setSortBy(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
        >
          <option value="nom">Trier par nom</option>
          <option value="region">Trier par région</option>
        </select>
      </div>

      {filtered.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-3">
          Aucun vin trouvé
        </div>
      )}

      {filtered.map((w) => (
        <Etiquette
          key={w.id}
          accent={COULEUR_ACCENT[w.couleur] || COLORS.vert}
          className="mb-2 p-3"
          style={{ cursor: "pointer" }}
        >
          <div onClick={() => setSelectedId(w.id)} className="flex items-start justify-between gap-2">
            <div className="flex-1 min-w-0">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold truncate">
                {w.nom}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 flex items-center gap-2 flex-wrap mt-0.5">
                <span
                  style={{ background: `${COULEUR_ACCENT[w.couleur]}22`, color: COULEUR_ACCENT[w.couleur] }}
                  className="px-1.5 py-0.5 rounded text-[10px] font-medium"
                >
                  {w.couleur}
                </span>
                {w.region && (
                  <span style={{ color: COLORS.moutarde }} className="text-[10px] font-medium uppercase tracking-wide">
                    {w.region}
                  </span>
                )}
                {w.origine && (
                  <span className="flex items-center gap-1">
                    <MapPin size={11} /> {w.origine}
                  </span>
                )}
                {w.cepage && (
                  <span className="flex items-center gap-1">
                    <Grape size={11} /> {w.cepage}
                  </span>
                )}
              </div>
            </div>
          </div>
        </Etiquette>
      ))}

      {!showForm ? (
        <button
          onClick={openNewForm}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mt-2"
        >
          <Plus size={16} /> Ajouter un vin
        </button>
      ) : (
        <div style={{ background: COLORS.card }} className="rounded-xl p-4 mt-2 shadow">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              {editingId ? "Modifier le vin" : "Nouveau vin"}
            </div>
            <button
              onClick={() => {
                setShowForm(false);
                setEditingId(null);
              }}
            >
              <X size={16} />
            </button>
          </div>

          <input
            value={form.nom}
            onChange={(e) => setForm({ ...form, nom: e.target.value })}
            placeholder="Nom du vin / domaine"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <select
            value={form.couleur}
            onChange={(e) => setForm({ ...form, couleur: e.target.value })}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
          >
            {COULEURS_VIN.map((c) => (
              <option key={c} value={c}>
                {c}
              </option>
            ))}
          </select>

          <select
            value={form.region}
            onChange={(e) => setForm({ ...form, region: e.target.value })}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
          >
            {REGIONS_VIN.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>

          <input
            value={form.origine}
            onChange={(e) => setForm({ ...form, origine: e.target.value })}
            placeholder="Origine (ex: Bandol, Côtes de Provence…)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <input
            value={form.cepage}
            onChange={(e) => setForm({ ...form, cepage: e.target.value })}
            placeholder="Cépage(s) (ex: Mourvèdre, Grenache…)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <input
            value={form.prix}
            onChange={(e) => setForm({ ...form, prix: e.target.value })}
            placeholder="Prix (ex: 18,90 €)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <textarea
            value={form.conseil}
            onChange={(e) => setForm({ ...form, conseil: e.target.value })}
            placeholder="Conseil culinaire (accords mets-vins…)"
            rows={2}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none resize-none"
          />

          <button onClick={saveWine} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            {editingId ? "Enregistrer les modifications" : "Ajouter à la cave"}
          </button>
        </div>
      )}

      {selected && (
        <div
          className="fixed inset-0 flex items-center justify-center z-20 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => setSelectedId(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 440 }}
            className="w-full p-6 max-h-[85vh] overflow-y-auto shadow-2xl"
          >
            <div className="flex items-start justify-between mb-1">
              <div
                style={{ background: `${COULEUR_ACCENT[selected.couleur]}22`, color: COULEUR_ACCENT[selected.couleur] }}
                className="px-2 py-0.5 rounded text-xs font-medium"
              >
                {selected.couleur}
              </div>
              <button onClick={() => setSelectedId(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>

            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl mb-3">
              {selected.nom}
            </div>

            {selected.region && (
              <div style={{ color: COLORS.moutarde }} className="text-xs font-medium uppercase tracking-wide mb-2">
                {selected.region}
              </div>
            )}

            {selected.origine && (
              <div className="flex items-start gap-2 mb-2">
                <MapPin size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Origine
                  </div>
                  <button
                    onClick={() => setInfoAppellation(selected.origine)}
                    className="text-sm underline decoration-dotted underline-offset-2 text-left"
                    style={{ color: COLORS.vert }}
                  >
                    {selected.origine}
                  </button>
                </div>
              </div>
            )}

            {selected.cepage && (
              <div className="flex items-start gap-2 mb-2">
                <Grape size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-0.5">
                    Cépage
                  </div>
                  <div className="flex flex-wrap gap-x-1.5 gap-y-0.5">
                    {selected.cepage.split(",").map((c, i) => {
                      const trimmed = c.trim();
                      if (!trimmed) return null;
                      return (
                        <button
                          key={i}
                          onClick={() => setInfoCepage(trimmed)}
                          className="text-sm underline decoration-dotted underline-offset-2"
                          style={{ color: COLORS.vert }}
                        >
                          {trimmed}
                        </button>
                      );
                    })}
                  </div>
                </div>
              </div>
            )}

            {selected.prix && (
              <div className="mb-2">
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                  Prix
                </div>
                <div style={{ color: COLORS.moutarde }} className="text-sm font-medium">
                  {selected.prix}
                </div>
              </div>
            )}

            {selected.conseil && (
              <div className="flex items-start gap-2 mb-4 mt-3">
                <UtensilsCrossed size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-0.5">
                    Conseil culinaire
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm leading-relaxed">
                    {selected.conseil}
                  </div>
                </div>
              </div>
            )}

            <div className="flex gap-2 mt-2">
              <button
                onClick={() => openEditForm(selected)}
                style={{ borderColor: COLORS.vert, color: COLORS.vert }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Pencil size={14} /> Modifier
              </button>
              <button
                onClick={() => removeWine(selected.id)}
                style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
                className="flex-1 border-2 rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2"
              >
                <Trash2 size={14} /> Retirer
              </button>
            </div>
          </div>
        </div>
      )}

      {infoCepage && (
        <InfoModal
          icon={Grape}
          title={infoCepage}
          badge={findCepageInfo(infoCepage)?.origine ? `Origine : ${findCepageInfo(infoCepage).origine}` : null}
          subtitle={findCepageInfo(infoCepage)?.profil ? `Profil aromatique : ${findCepageInfo(infoCepage).profil}` : null}
          description={
            findCepageInfo(infoCepage)?.description ||
            "Pas encore de fiche pour ce cépage — tu peux enrichir le conseil culinaire du vin en attendant."
          }
          onClose={() => setInfoCepage(null)}
        />
      )}

      {infoAppellation && (
        <InfoModal
          icon={MapPin}
          title={infoAppellation}
          badge={findAppellationInfo(infoAppellation)?.region ? `Région : ${findAppellationInfo(infoAppellation).region}` : null}
          description={
            findAppellationInfo(infoAppellation)?.description ||
            "Pas encore de fiche pour cette origine — n'hésite pas à compléter la description du vin en attendant."
          }
          onClose={() => setInfoAppellation(null)}
        />
      )}
    </div>
  );
}

function InfoModal({ icon: Icon, title, badge, subtitle, description, onClose }) {
  return (
    <div
      className="fixed inset-0 z-30 flex items-center justify-center p-4"
      style={{ background: "rgba(38,36,33,0.55)" }}
      onClick={onClose}
    >
      <div
        onClick={(e) => e.stopPropagation()}
        style={{ background: COLORS.card, color: COLORS.ardoise, maxWidth: 400 }}
        className="rounded-xl p-6 w-full relative shadow-lg"
      >
        <button onClick={onClose} className="absolute top-4 right-4 opacity-50 hover:opacity-100">
          <X size={18} />
        </button>
        <div className="flex items-center gap-2 mb-1">
          <Icon size={16} style={{ color: COLORS.vert }} />
          {badge && (
            <span style={{ color: COLORS.vert }} className="text-[11px] uppercase tracking-wider font-medium">
              {badge}
            </span>
          )}
        </div>
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl capitalize mb-2">
          {title}
        </div>
        {subtitle && (
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
            {subtitle}
          </div>
        )}
        <p className="text-sm leading-relaxed">{description}</p>
      </div>
    </div>
  );
}

const MONTHS_FR = [
  "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
  "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre",
];

function daysInMonth(year, monthIndex) {
  return new Date(year, monthIndex + 1, 0).getDate();
}

function firstWeekdayOffset(year, monthIndex) {
  const d = new Date(year, monthIndex, 1).getDay();
  return d === 0 ? 6 : d - 1;
}

function dateInRange(dateStr, start, end) {
  return dateStr >= start && dateStr <= end;
}

const CONGE_COLOR_PALETTE = [
  { nom: "Corail", valeur: "#FF385C" },
  { nom: "Turquoise", valeur: "#00A699" },
  { nom: "Ambre", valeur: "#FFB400" },
  { nom: "Violet", valeur: "#8B5CF6" },
  { nom: "Bleu", valeur: "#2563EB" },
  { nom: "Rose", valeur: "#EC4899" },
  { nom: "Vert forêt", valeur: "#1F4D36" },
  { nom: "Orange", valeur: "#EA580C" },
];

function defaultCongeColor(employeeName) {
  let hash = 0;
  for (let i = 0; i < employeeName.length; i++) {
    hash = employeeName.charCodeAt(i) + ((hash << 5) - hash);
  }
  const index = Math.abs(hash) % CONGE_COLOR_PALETTE.length;
  return CONGE_COLOR_PALETTE[index].valeur;
}

function getCongeColor(employeeName, employees) {
  const emp = employees.find((e) => e.name === employeeName);
  return (emp && emp.congeColor) || defaultCongeColor(employeeName);
}

function suggererRemplacants(demande, employees, conges) {
  return employees.filter((e) => {
    if (!estVisible(e)) return false;
    if (e.name === demande.employeeName || e.rayon !== demande.rayon) return false;
    const dejaAbsent = conges.some(
      (c) =>
        c.id !== demande.id &&
        c.employeeName === e.name &&
        c.status === "Validé" &&
        c.dateDebut <= demande.dateFin &&
        c.dateFin >= demande.dateDebut
    );
    return !dejaAbsent;
  });
}

function CongesTab({ me, employees, shifts, conges, saveConges }) {
  const canManage = me.role === "Chef" || me.role === "Second";
  const [dateDebut, setDateDebut] = useState(todayKey());
  const [dateFin, setDateFin] = useState(todayKey());
  const [motif, setMotif] = useState("");
  const [showForm, setShowForm] = useState(false);
  const [year, setYear] = useState(new Date().getFullYear());

  const soumettre = async () => {
    if (!dateDebut || !dateFin || dateFin < dateDebut) return;
    const demande = {
      id: uid(),
      employeeName: me.name,
      rayon: me.rayon,
      dateDebut,
      dateFin,
      motif: motif.trim(),
      status: "En attente",
      createdAt: new Date().toISOString(),
    };
    await saveConges([...conges, demande]);
    setMotif("");
    setShowForm(false);
  };

  const setStatus = async (id, status) => {
    await saveConges(conges.map((c) => (c.id === id ? { ...c, status } : c)));
  };

  const supprimer = async (id) => {
    await saveConges(conges.filter((c) => c.id !== id));
  };

  const visibles = canManage ? conges : conges.filter((c) => c.employeeName === me.name);
  const sorted = [...visibles].sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  const congesValides = conges.filter((c) => c.status === "Validé");

  return (
    <div>
      <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-3">
        Congés
      </div>

      {!showForm ? (
        <button
          onClick={() => setShowForm(true)}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mb-5"
        >
          <Plus size={16} /> Demander un congé
        </button>
      ) : (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-5">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              Nouvelle demande
            </div>
            <button onClick={() => setShowForm(false)}>
              <X size={16} />
            </button>
          </div>
          <div className="flex gap-2 mb-2">
            <div className="flex-1">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Du
              </div>
              <input
                type="date"
                value={dateDebut}
                onChange={(e) => setDateDebut(e.target.value)}
                className="w-full border rounded-lg px-3 py-2 text-sm"
              />
            </div>
            <div className="flex-1">
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Au
              </div>
              <input
                type="date"
                value={dateFin}
                onChange={(e) => setDateFin(e.target.value)}
                className="w-full border rounded-lg px-3 py-2 text-sm"
              />
            </div>
          </div>
          <textarea
            value={motif}
            onChange={(e) => setMotif(e.target.value)}
            placeholder="Motif (optionnel)"
            rows={2}
            style={{ borderColor: "#EBEBEB" }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none resize-none"
          />
          <button onClick={soumettre} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Envoyer la demande
          </button>
        </div>
      )}

      <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
        {canManage ? "Demandes de l'équipe" : "Mes demandes"}
      </div>

      {sorted.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic mb-5">
          Aucune demande
        </div>
      )}

      {sorted.map((c) => {
        const remplacants = c.status === "En attente" ? suggererRemplacants(c, employees, conges) : [];
        return (
          <Etiquette
            key={c.id}
            accent={c.status === "Validé" ? COLORS.vertClair : c.status === "Refusé" ? COLORS.tomate : COLORS.moutarde}
            className="mb-2 p-3"
          >
            <div className="flex items-start justify-between mb-1">
              <div>
                <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                  {c.dateDebut} → {c.dateFin}
                </div>
                {canManage && (
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    {c.employeeName} · {c.rayon}
                  </div>
                )}
                {c.motif && (
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 mt-0.5">
                    {c.motif}
                  </div>
                )}
              </div>
              <span
                style={{
                  color: c.status === "Validé" ? COLORS.vertClair : c.status === "Refusé" ? COLORS.tomate : COLORS.moutarde,
                }}
                className="text-xs font-medium shrink-0"
              >
                {c.status}
              </span>
            </div>

            {canManage && c.status === "En attente" && remplacants.length > 0 && (
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 mt-1 flex items-start gap-1">
                <ArrowLeftRight size={12} className="mt-0.5 shrink-0" />
                Remplaçants possibles : {remplacants.map((r) => r.name).join(", ")}
              </div>
            )}

            {canManage && c.status === "En attente" && (
              <div className="flex gap-2 mt-2">
                <button
                  onClick={() => setStatus(c.id, "Validé")}
                  style={{ color: COLORS.vertClair }}
                  className="text-xs font-medium flex items-center gap-1"
                >
                  <Check size={12} /> Valider
                </button>
                <button
                  onClick={() => setStatus(c.id, "Refusé")}
                  style={{ color: COLORS.tomate }}
                  className="text-xs font-medium flex items-center gap-1"
                >
                  <X size={12} /> Refuser
                </button>
              </div>
            )}
            {(c.employeeName === me.name || canManage) && (
              <button
                onClick={() => supprimer(c.id)}
                style={{ color: COLORS.ardoise }}
                className="text-xs font-medium opacity-50 mt-2"
              >
                Supprimer
              </button>
            )}
          </Etiquette>
        );
      })}

      <div className="flex items-center justify-between mt-6 mb-3">
        <button onClick={() => setYear(year - 1)} style={{ color: COLORS.vert }}>
          <ChevronLeft size={18} />
        </button>
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-sm font-semibold">
          Calendrier des congés validés — {year}
        </div>
        <button onClick={() => setYear(year + 1)} style={{ color: COLORS.vert }}>
          <ChevronRight size={18} />
        </button>
      </div>

      {MONTHS_FR.map((moisNom, monthIndex) => {
        const total = daysInMonth(year, monthIndex);
        const offset = firstWeekdayOffset(year, monthIndex);
        const cells = [...Array(offset).fill(null), ...Array.from({ length: total }, (_, i) => i + 1)];
        const monthStart = `${year}-${String(monthIndex + 1).padStart(2, "0")}-01`;
        const monthEnd = `${year}-${String(monthIndex + 1).padStart(2, "0")}-${String(total).padStart(2, "0")}`;
        const congesDuMois = congesValides.filter((c) => c.dateDebut <= monthEnd && c.dateFin >= monthStart);
        return (
          <div key={moisNom} className="mb-3">
            <div style={{ color: COLORS.ardoise }} className="text-xs font-medium opacity-70 mb-1">
              {moisNom}
            </div>
            <div className="grid grid-cols-7 gap-0.5">
              {cells.map((day, i) => {
                if (day === null) return <div key={`empty-${i}`} />;
                const dateStr = `${year}-${String(monthIndex + 1).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
                const congesJour = congesValides.filter((c) => dateInRange(dateStr, c.dateDebut, c.dateFin));
                const couleursJour = congesJour.map((c) => getCongeColor(c.employeeName, employees));
                let background = "transparent";
                if (couleursJour.length === 1) {
                  background = couleursJour[0];
                } else if (couleursJour.length > 1) {
                  const step = 100 / couleursJour.length;
                  background = `linear-gradient(90deg, ${couleursJour
                    .map((c, ci) => `${c} ${ci * step}%, ${c} ${(ci + 1) * step}%`)
                    .join(", ")})`;
                }
                return (
                  <div
                    key={dateStr}
                    style={{
                      background,
                      color: couleursJour.length > 0 ? "#fff" : COLORS.ardoise,
                    }}
                    className="text-[9px] rounded flex items-center justify-center aspect-square"
                  >
                    {day}
                  </div>
                );
              })}
            </div>
            {congesDuMois.length > 0 && (
              <div className="mt-1.5 space-y-0.5">
                {congesDuMois.map((c) => (
                  <div key={c.id} style={{ color: COLORS.ardoise }} className="text-[11px] flex items-center gap-1.5">
                    <span
                      style={{ background: getCongeColor(c.employeeName, employees) }}
                      className="w-2 h-2 rounded-full shrink-0"
                    />
                    <span style={{ color: getCongeColor(c.employeeName, employees), fontWeight: 600 }}>{c.employeeName}</span>
                    <span className="opacity-60"> · {c.dateDebut} → {c.dateFin}</span>
                  </div>
                ))}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );
}

function AnnoncesTab({ me, announcements, saveAnnouncements, adminCode }) {
  const [text, setText] = useState("");
  const [important, setImportant] = useState(false);
  const [confirmingRemoveId, setConfirmingRemoveId] = useState(null);
  const [removeCodeInput, setRemoveCodeInput] = useState("");
  const [removeError, setRemoveError] = useState("");

  const post = async () => {
    if (!text.trim()) return;
    const next = [
      { id: uid(), author: me.name, rayon: me.rayon, text: text.trim(), date: new Date().toISOString(), important },
      ...announcements,
    ];
    await saveAnnouncements(next);
    if (important) {
      sendPushNotification({
        title: "📢 Annonce importante",
        body: `${me.name} : ${text.trim()}`,
        url: "/",
      });
    }
    setText("");
    setImportant(false);
  };

  const askRemove = (id) => {
    setConfirmingRemoveId(id);
    setRemoveCodeInput("");
    setRemoveError("");
  };

  const confirmRemove = async (id) => {
    if (!adminCode) {
      setRemoveError("Aucun code chef n'a encore été généré. Demande au chef de le générer depuis son profil.");
      return;
    }
    if (removeCodeInput.trim() !== adminCode) {
      setRemoveError("Code chef incorrect.");
      return;
    }
    await saveAnnouncements(announcements.filter((a) => a.id !== id));
    setConfirmingRemoveId(null);
    setRemoveCodeInput("");
    setRemoveError("");
  };

  const sorted = [...announcements].sort((a, b) => new Date(b.date) - new Date(a.date));

  return (
    <div>
      <div style={{ background: COLORS.card }} className="rounded-xl p-4 shadow mb-4">
        <textarea
          value={text}
          onChange={(e) => setText(e.target.value)}
          placeholder="Écrire une annonce pour l'équipe…"
          rows={3}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 text-sm outline-none resize-none mb-2"
        />
        <div className="flex items-center justify-between">
          <label style={{ color: COLORS.ardoise }} className="flex items-center gap-1.5 text-xs">
            <input type="checkbox" checked={important} onChange={(e) => setImportant(e.target.checked)} />
            Important
          </label>
          <button onClick={post} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 py-1.5 text-sm font-medium">
            Publier
          </button>
        </div>
      </div>

      {sorted.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune annonce
        </div>
      )}

      {sorted.map((a) => (
        <Etiquette key={a.id} accent={a.important ? COLORS.tomate : COLORS.vertClair} className="mb-2 p-3">
          <div className="flex items-start justify-between mb-1">
            <div className="flex items-center gap-1.5">
              {a.important && <AlertTriangle size={13} color={COLORS.tomate} />}
              <span style={{ color: COLORS.vert }} className="text-sm font-semibold">
                {a.author}
              </span>
              <span style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
                · {a.rayon}
              </span>
            </div>
            {(a.author === me.name || me.role === "Chef" || me.role === "Second") && (
              <button onClick={() => askRemove(a.id)} className="opacity-30 hover:opacity-100">
                <X size={14} />
              </button>
            )}
          </div>
          <div
            style={{ color: COLORS.ardoise, fontWeight: a.important ? 700 : 400 }}
            className="text-sm mb-1"
          >
            {a.text}
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40">
            {new Date(a.date).toLocaleString("fr-FR", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" })}
          </div>

          {confirmingRemoveId === a.id && (
            <div className="mt-2 pt-2" style={{ borderTop: `1px solid ${COLORS.vert}22` }}>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                Code chef pour confirmer la suppression
              </div>
              <div className="flex gap-2">
                <input
                  value={removeCodeInput}
                  onChange={(e) => setRemoveCodeInput(e.target.value)}
                  placeholder="Code à 6 chiffres"
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="flex-1 border rounded-lg px-3 py-1.5 text-sm outline-none"
                />
                <button
                  onClick={() => confirmRemove(a.id)}
                  style={{ background: COLORS.tomate }}
                  className="text-white rounded-lg px-3 text-sm"
                >
                  Confirmer
                </button>
                <button
                  onClick={() => setConfirmingRemoveId(null)}
                  style={{ color: COLORS.ardoise }}
                  className="text-xs opacity-60 px-1"
                >
                  Annuler
                </button>
              </div>
              {removeError && (
                <div style={{ color: COLORS.tomate }} className="text-xs mt-1 flex items-center gap-1">
                  <AlertTriangle size={12} /> {removeError}
                </div>
              )}
            </div>
          )}
        </Etiquette>
      ))}
    </div>
  );
}

const ROLE_BADGE_COLOR = {
  Chef: "#FFB400",
  Second: "#00A699",
  Employé: "#717171",
};

function EquipeTab({ employees }) {
  const [selectedId, setSelectedId] = useState(null);
  const selected = employees.find((e) => e.id === selectedId);

  return (
    <div>
      {employees.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Personne n'a encore rejoint l'appli
        </div>
      )}
      <div className="flex flex-wrap gap-2">
        {employees.filter(estVisible).map((p) => (
          <button
            key={p.id}
            onClick={() => setSelectedId(p.id)}
            style={{ background: COLORS.card, borderLeft: `3px solid ${COLORS.vert}` }}
            className="px-3 py-1.5 rounded-lg text-sm text-left flex items-center gap-1"
          >
            {p.role === "Chef" && <Crown size={12} color={COLORS.moutarde} />}
            <span style={{ color: COLORS.ardoise }}>{p.name}</span>
          </button>
        ))}
      </div>

      {selected && (
        <div
          className="fixed inset-0 flex items-end sm:items-center justify-center z-20"
          style={{ background: "rgba(38,36,33,0.45)" }}
          onClick={() => setSelectedId(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: "20px 20px 0 0", maxWidth: 400 }}
            className="w-full sm:rounded-2xl p-6 max-h-[90vh] overflow-y-auto"
          >
            <div className="flex items-start justify-between mb-4">
              <div
                style={{
                  background: `${ROLE_BADGE_COLOR[selected.role || "Employé"]}22`,
                  color: ROLE_BADGE_COLOR[selected.role || "Employé"],
                }}
                className="px-2 py-0.5 rounded text-xs font-medium flex items-center gap-1"
              >
                {selected.role === "Chef" && <Crown size={12} />}
                {selected.role || "Employé"}
              </div>
              <button onClick={() => setSelectedId(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>

            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-2xl mb-4">
              {selected.name}
            </div>

          </div>
        </div>
      )}
    </div>
  );
}

function DatePickerCalendar({ value, onChange }) {
  const [open, setOpen] = useState(false);
  const parsed = new Date(value + "T00:00:00");
  const [viewYear, setViewYear] = useState(parsed.getFullYear());
  const [viewMonth, setViewMonth] = useState(parsed.getMonth());

  const openCalendar = () => {
    const d = new Date(value + "T00:00:00");
    setViewYear(d.getFullYear());
    setViewMonth(d.getMonth());
    setOpen(true);
  };

  const total = daysInMonth(viewYear, viewMonth);
  const offset = firstWeekdayOffset(viewYear, viewMonth);
  const cells = [...Array(offset).fill(null), ...Array.from({ length: total }, (_, i) => i + 1)];
  const todayStr = todayKey();

  const prevMonth = () => {
    if (viewMonth === 0) {
      setViewYear((y) => y - 1);
      setViewMonth(11);
    } else {
      setViewMonth((m) => m - 1);
    }
  };
  const nextMonth = () => {
    if (viewMonth === 11) {
      setViewYear((y) => y + 1);
      setViewMonth(0);
    } else {
      setViewMonth((m) => m + 1);
    }
  };

  const selectDay = (day) => {
    const dateStr = `${viewYear}-${String(viewMonth + 1).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
    onChange(dateStr);
    setOpen(false);
  };

  const dateAffichee = parsed.toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long", year: "numeric" });

  return (
    <>
      <button
        onClick={openCalendar}
        style={{ borderColor: `${COLORS.vert}33`, color: COLORS.ardoise }}
        className="border rounded-lg px-3 py-2 mb-4 text-sm flex items-center gap-2"
      >
        <CalendarDays size={14} color={COLORS.vert} />
        <span className="capitalize">{dateAffichee}</span>
      </button>

      {open && (
        <div
          className="fixed inset-0 flex items-center justify-center z-40 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => setOpen(false)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 340 }}
            className="w-full p-5 shadow-2xl"
          >
            <div className="flex items-center justify-between mb-3">
              <button onClick={prevMonth} style={{ color: COLORS.vert }}>
                <ChevronLeft size={20} />
              </button>
              <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-sm font-medium">
                {MONTHS_FR[viewMonth]} {viewYear}
              </div>
              <button onClick={nextMonth} style={{ color: COLORS.vert }}>
                <ChevronRight size={20} />
              </button>
            </div>

            <div className="grid grid-cols-7 gap-1 mb-1">
              {["L", "M", "M", "J", "V", "S", "D"].map((j, i) => (
                <div key={i} style={{ color: COLORS.ardoise }} className="text-[10px] text-center opacity-50 font-medium">
                  {j}
                </div>
              ))}
            </div>

            <div className="grid grid-cols-7 gap-1">
              {cells.map((day, i) => {
                if (day === null) return <div key={`empty-${i}`} />;
                const dateStr = `${viewYear}-${String(viewMonth + 1).padStart(2, "0")}-${String(day).padStart(2, "0")}`;
                const estSelectionne = dateStr === value;
                const estAujourdhui = dateStr === todayStr;
                return (
                  <button
                    key={dateStr}
                    onClick={() => selectDay(day)}
                    style={{
                      background: estSelectionne ? COLORS.vert : "transparent",
                      color: estSelectionne ? "#fff" : COLORS.ardoise,
                      border: !estSelectionne && estAujourdhui ? `1px solid ${COLORS.vert}` : "none",
                    }}
                    className="text-xs rounded-full aspect-square flex items-center justify-center"
                  >
                    {day}
                  </button>
                );
              })}
            </div>

            <button
              onClick={() => {
                onChange(todayStr);
                setOpen(false);
              }}
              style={{ color: COLORS.vert }}
              className="w-full text-xs font-medium mt-3 py-1"
            >
              Revenir à aujourd'hui
            </button>
          </div>
        </div>
      )}
    </>
  );
}

function SuiviEquipeTab({ employees, tasks, taskStatuses }) {
  const [selectedTask, setSelectedTask] = useState(null);
  const [selectedDate, setSelectedDate] = useState(todayKey());
  const jourSelectionne = dayOfWeekFromDateStr(selectedDate);
  const estAujourdhui = selectedDate === todayKey();

  const tachesActives = tasks
    .filter((t) => isTaskActiveToday(t, selectedDate, jourSelectionne))
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, selectedDate) }));

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
        Qui fait quoi{estAujourdhui ? " aujourd'hui" : ""}, et dans quel rayon
      </div>

      <DatePickerCalendar value={selectedDate} onChange={setSelectedDate} />

      {employees.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Personne n'a encore rejoint l'appli
        </div>
      )}

      {employees.filter(estVisible).map((e) => {
        const mesTaches = tachesActives.filter(
          (t) => (t.assignedTo && t.assignedTo.includes(e.name)) || t.status.claimedBy === e.name
        );
        return (
          <Etiquette key={e.id} accent={COLORS.vert} className="mb-2 p-3">
            <div className="flex items-center justify-between mb-1.5">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium flex items-center gap-1">
                {e.role === "Chef" && <Crown size={12} color={COLORS.moutarde} />}
                {e.name}
              </div>
              <div className="flex items-center gap-1">
                {e.modeActuel && (
                  <span
                    style={{
                      background: `${
                        e.modeActuel === "livraison"
                          ? COLORS.moutarde
                          : e.modeActuel === "reassort"
                          ? COLORS.vertClair
                          : e.modeActuel === "dimanche"
                          ? COLORS.tomate
                          : COLORS.vert
                      }18`,
                      color:
                        e.modeActuel === "livraison"
                          ? COLORS.moutarde
                          : e.modeActuel === "reassort"
                          ? COLORS.vertClair
                          : e.modeActuel === "dimanche"
                          ? COLORS.tomate
                          : COLORS.vert,
                    }}
                    className="text-[10px] font-medium px-2 py-0.5 rounded"
                  >
                    {e.modeActuel === "livraison" ? "Livraison" : e.modeActuel === "reassort" ? "Réassort" : e.modeActuel === "dimanche" ? "Dimanche" : "Stand"}
                  </span>
                )}
                <span
                  style={{ background: `${COLORS.vert}18`, color: COLORS.vert }}
                  className="text-[10px] font-medium px-2 py-0.5 rounded"
                >
                  {e.rayon || "—"}
                </span>
              </div>
            </div>
            {mesTaches.length === 0 ? (
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40 italic">
                {estAujourdhui ? "Aucune tâche prise aujourd'hui" : "Aucune tâche prise ce jour-là"}
              </div>
            ) : (
              mesTaches.map((t) => (
                <button
                  key={t.id}
                  onClick={() => setSelectedTask(t)}
                  className="w-full text-xs flex items-center justify-between py-1 text-left"
                >
                  <span
                    style={{ color: COLORS.vert, textDecoration: t.status.done ? "line-through" : "none" }}
                    className="opacity-90 underline decoration-dotted underline-offset-2"
                  >
                    {t.label}
                  </span>
                  <span style={{ color: t.status.done ? COLORS.vertClair : COLORS.moutarde }} className="font-medium shrink-0 ml-2">
                    {t.status.done ? "Fait" : "En cours"}
                  </span>
                </button>
              ))
            )}
          </Etiquette>
        );
      })}

      {selectedTask && (
        <div
          className="fixed inset-0 flex items-center justify-center z-20 p-4"
          style={{ background: "rgba(38,36,33,0.55)" }}
          onClick={() => setSelectedTask(null)}
        >
          <div
            onClick={(e) => e.stopPropagation()}
            style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 400 }}
            className="w-full p-6 shadow-2xl"
          >
            <div className="flex items-start justify-between mb-3">
              <span
                style={{
                  background: `${selectedTask.status.done ? COLORS.vertClair : COLORS.moutarde}22`,
                  color: selectedTask.status.done ? COLORS.vertClair : COLORS.moutarde,
                }}
                className="px-2 py-0.5 rounded text-xs font-medium"
              >
                {selectedTask.status.done ? "Fait" : "En cours"}
              </span>
              <button onClick={() => setSelectedTask(null)}>
                <X size={20} color={COLORS.ardoise} />
              </button>
            </div>

            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.vert }} className="text-xl mb-4">
              {selectedTask.label}
            </div>

            <div className="space-y-2.5">
              <div className="flex items-start gap-2">
                <MapPin size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Rayon
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm">
                    {selectedTask.rayon}
                  </div>
                </div>
              </div>

              <div className="flex items-start gap-2">
                {selectedTask.type === "periodique" ? (
                  <Repeat size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                ) : (
                  <Calendar size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                )}
                <div>
                  <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                    Fréquence
                  </div>
                  <div style={{ color: COLORS.ardoise }} className="text-sm">
                    {selectedTask.type === "periodique"
                      ? selectedTask.frequency === "quotidien"
                        ? "Tous les jours"
                        : (selectedTask.daysOfWeek || []).join(", ") || "Hebdomadaire"
                      : "Ponctuelle"}
                  </div>
                </div>
              </div>

              {selectedTask.heure && (
                <div className="flex items-start gap-2">
                  <Clock size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      Heure
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm">
                      {selectedTask.heure}
                    </div>
                  </div>
                </div>
              )}

              {selectedTask.assignedTo && selectedTask.assignedTo.length > 0 && (
                <div className="flex items-start gap-2">
                  <Users size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      Assignée à
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm">
                      {selectedTask.assignedTo.join(", ")}
                    </div>
                  </div>
                </div>
              )}

              {selectedTask.status.done ? (
                <div className="flex items-start gap-2">
                  <Check size={14} style={{ color: COLORS.vertClair }} className="mt-0.5 shrink-0" />
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      Faite par
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm">
                      {selectedTask.status.doneBy}
                    </div>
                  </div>
                </div>
              ) : selectedTask.status.claimedBy ? (
                <div className="flex items-start gap-2">
                  <Lock size={14} style={{ color: COLORS.ardoise }} className="mt-0.5 opacity-60 shrink-0" />
                  <div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      Prise par
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-sm">
                      {selectedTask.status.claimedBy}
                    </div>
                  </div>
                </div>
              ) : null}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function RayonsManager({ rayonsVersion, saveRayonsList }) {
  const [localRayons, setLocalRayons] = useState([...RAYONS]);
  const [newRayon, setNewRayon] = useState("");
  const [editingRayon, setEditingRayon] = useState(null);
  const [editValue, setEditValue] = useState("");
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  useEffect(() => {
    setLocalRayons([...RAYONS]);
  }, [rayonsVersion]);

  const ajouter = async () => {
    const nom = newRayon.trim();
    if (!nom) return;
    if (RAYONS.some((r) => r.toLowerCase() === nom.toLowerCase())) {
      setError("Ce rayon existe déjà.");
      return;
    }
    setError("");
    setMessage("");
    await saveRayonsList([...RAYONS, nom]);
    setNewRayon("");
    setMessage(`Rayon « ${nom} » ajouté.`);
  };

  const commencerEdition = (nom) => {
    setEditingRayon(nom);
    setEditValue(nom);
    setError("");
    setMessage("");
  };

  const validerEdition = async () => {
    const nouveauNom = editValue.trim();
    if (!nouveauNom) return;
    if (
      nouveauNom.toLowerCase() !== editingRayon.toLowerCase() &&
      RAYONS.some((r) => r.toLowerCase() === nouveauNom.toLowerCase())
    ) {
      setError("Ce nom de rayon existe déjà.");
      return;
    }
    setError("");
    const next = RAYONS.map((r) => (r === editingRayon ? nouveauNom : r));
    await saveRayonsList(next);
    setEditingRayon(null);
    setEditValue("");
    setMessage(`Rayon renommé en « ${nouveauNom} ».`);
  };

  const supprimer = async (nom) => {
    await saveRayonsList(RAYONS.filter((r) => r !== nom));
    setMessage(`Rayon « ${nom} » supprimé.`);
  };

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Gère la liste des rayons disponibles dans toute l'application.
      </div>

      <div
        style={{ background: `${COLORS.moutarde}18`, color: COLORS.ardoise }}
        className="rounded-lg px-3 py-2 mb-4 text-xs flex items-start gap-2"
      >
        <AlertTriangle size={13} color={COLORS.moutarde} className="mt-0.5 shrink-0" />
        <div>
          Renommer ou supprimer un rayon ne met pas à jour automatiquement les produits, tâches, plannings ou
          comptes déjà associés à l'ancien nom — pense à les réaffecter si besoin.
        </div>
      </div>

      <div className="flex gap-2 mb-2">
        <input
          value={newRayon}
          onChange={(e) => setNewRayon(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && ajouter()}
          placeholder="Nouveau rayon…"
          style={{ borderColor: `${COLORS.vert}33` }}
          className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
        />
        <button onClick={ajouter} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
          Ajouter
        </button>
      </div>
      {error && (
        <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
          <AlertTriangle size={12} /> {error}
        </div>
      )}
      {message && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-2">
          {message}
        </div>
      )}

      <div className="mt-3">
        {localRayons.map((r) => (
          <Etiquette key={r} accent={COLORS.vert} className="mb-2 p-3">
            {editingRayon === r ? (
              <div className="flex gap-2">
                <input
                  value={editValue}
                  onChange={(e) => setEditValue(e.target.value)}
                  onKeyDown={(e) => e.key === "Enter" && validerEdition()}
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="flex-1 border rounded-lg px-2 py-1.5 text-sm outline-none"
                />
                <button onClick={validerEdition} style={{ background: COLORS.vert }} className="text-white rounded-lg px-3 text-xs">
                  OK
                </button>
                <button onClick={() => setEditingRayon(null)} style={{ color: COLORS.ardoise }} className="text-xs opacity-60 px-1">
                  Annuler
                </button>
              </div>
            ) : (
              <div className="flex items-center justify-between">
                <span style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                  {r}
                </span>
                <div className="flex gap-2">
                  <button onClick={() => commencerEdition(r)} className="opacity-60 hover:opacity-100">
                    <Pencil size={14} color={COLORS.vert} />
                  </button>
                  <button onClick={() => supprimer(r)} className="opacity-40 hover:opacity-100">
                    <Trash2 size={14} color={COLORS.tomate} />
                  </button>
                </div>
              </div>
            )}
          </Etiquette>
        ))}
      </div>
    </div>
  );
}

function CouleursManager({ colorsVersion, saveThemeColors, planStatusColorsVersion, savePlanStatusColors }) {
  const [draft, setDraft] = useState({
    vert: COLORS.vert,
    vertClair: COLORS.vertClair,
    moutarde: COLORS.moutarde,
    tomate: COLORS.tomate,
  });
  const [message, setMessage] = useState("");

  const [draftStatut, setDraftStatut] = useState({ ...PLAN_STATUS_COLORS });
  const [messageStatut, setMessageStatut] = useState("");

  useEffect(() => {
    setDraft({
      vert: COLORS.vert,
      vertClair: COLORS.vertClair,
      moutarde: COLORS.moutarde,
      tomate: COLORS.tomate,
    });
  }, [colorsVersion]);

  useEffect(() => {
    setDraftStatut({ ...PLAN_STATUS_COLORS });
  }, [planStatusColorsVersion]);

  const LABELS = {
    vert: "Couleur principale (boutons, accents)",
    vertClair: "Couleur secondaire (badges, succès)",
    moutarde: "Couleur d'alerte moyenne (attention)",
    tomate: "Couleur d'alerte forte (urgent, supprimer)",
  };

  const LABELS_STATUT = {
    fait: "Fait",
    partiel: "En cours",
    rien: "Rien de fait",
  };

  const appliquer = async () => {
    await saveThemeColors(draft);
    setMessage("Couleurs mises à jour pour toute l'équipe.");
    setTimeout(() => setMessage(""), 3000);
  };

  const reinitialiser = async () => {
    const defauts = {
      vert: DEFAULT_COLORS.vert,
      vertClair: DEFAULT_COLORS.vertClair,
      moutarde: DEFAULT_COLORS.moutarde,
      tomate: DEFAULT_COLORS.tomate,
    };
    setDraft(defauts);
    await saveThemeColors(defauts);
    setMessage("Couleurs réinitialisées.");
    setTimeout(() => setMessage(""), 3000);
  };

  const appliquerStatut = async () => {
    await savePlanStatusColors(draftStatut);
    setMessageStatut("Couleurs du Plan mises à jour pour toute l'équipe.");
    setTimeout(() => setMessageStatut(""), 3000);
  };

  const reinitialiserStatut = async () => {
    setDraftStatut({ ...DEFAULT_PLAN_STATUS_COLORS });
    await savePlanStatusColors(DEFAULT_PLAN_STATUS_COLORS);
    setMessageStatut("Couleurs du Plan réinitialisées.");
    setTimeout(() => setMessageStatut(""), 3000);
  };

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Personnalise les couleurs de l'application pour toute l'équipe.
      </div>

      {COULEURS_PERSONNALISABLES.map((key) => (
        <div key={key} style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-xl p-3 mb-3 flex items-center justify-between">
          <div>
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-0.5">
              {LABELS[key]}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 uppercase">
              {draft[key]}
            </div>
          </div>
          <input
            type="color"
            value={draft[key]}
            onChange={(e) => setDraft({ ...draft, [key]: e.target.value })}
            style={{ width: 44, height: 44, border: "none", borderRadius: 10, cursor: "pointer" }}
          />
        </div>
      ))}

      {message && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-3">
          {message}
        </div>
      )}

      <div className="flex gap-2 mb-6">
        <button onClick={reinitialiser} style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }} className="flex-1 border rounded-lg py-2 text-sm font-medium">
          Réinitialiser
        </button>
        <button onClick={appliquer} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2 text-sm font-medium">
          Appliquer
        </button>
      </div>

      <div style={{ color: COLORS.ardoise, borderTop: "1px solid #EBEBEB" }} className="text-sm font-medium pt-5 mb-1">
        Couleurs du Plan du magasin
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Les couleurs de statut affichées sur les cases du Plan — indépendantes des couleurs générales ci-dessus.
      </div>

      {["fait", "partiel", "rien"].map((key) => (
        <div key={key} style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-xl p-3 mb-3 flex items-center justify-between">
          <div>
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-0.5">
              {LABELS_STATUT[key]}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 uppercase">
              {draftStatut[key]}
            </div>
          </div>
          <input
            type="color"
            value={draftStatut[key]}
            onChange={(e) => setDraftStatut({ ...draftStatut, [key]: e.target.value })}
            style={{ width: 44, height: 44, border: "none", borderRadius: 10, cursor: "pointer" }}
          />
        </div>
      ))}

      {messageStatut && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-3">
          {messageStatut}
        </div>
      )}

      <div className="flex gap-2">
        <button onClick={reinitialiserStatut} style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }} className="flex-1 border rounded-lg py-2 text-sm font-medium">
          Réinitialiser
        </button>
        <button onClick={appliquerStatut} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2 text-sm font-medium">
          Appliquer
        </button>
      </div>
    </div>
  );
}

function PlanGridManager({ planGrid, savePlanGrid }) {
  const initial = planGrid || defaultPlanGrid();
  const [rows, setRows] = useState(initial.rows);
  const [cols, setCols] = useState(initial.cols);
  const [cells, setCells] = useState(initial.cells);
  const [message, setMessage] = useState("");

  const redimensionner = (newRows, newCols) => {
    const nextCells = {};
    for (let r = 0; r < newRows; r++) {
      for (let c = 0; c < newCols; c++) {
        const key = `${r}-${c}`;
        if (cells[key]) nextCells[key] = cells[key];
      }
    }
    setRows(newRows);
    setCols(newCols);
    setCells(nextCells);
  };

  const changerCellule = (r, c, rayon) => {
    const key = `${r}-${c}`;
    setCells((prev) => {
      const next = { ...prev };
      if (rayon) next[key] = rayon;
      else delete next[key];
      return next;
    });
  };

  const enregistrer = async () => {
    await savePlanGrid({ rows, cols, cells });
    setMessage("Disposition du plan enregistrée.");
    setTimeout(() => setMessage(""), 3000);
  };

  const reinitialiser = async () => {
    const d = defaultPlanGrid();
    setRows(d.rows);
    setCols(d.cols);
    setCells(d.cells);
    await savePlanGrid(d);
    setMessage("Disposition réinitialisée automatiquement.");
    setTimeout(() => setMessage(""), 3000);
  };

  const lignes = Array.from({ length: rows }, (_, r) => r);
  const colonnes = Array.from({ length: cols }, (_, c) => c);

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Choisis le nombre de cases du plan (lignes × colonnes) et affecte un rayon à chaque case.
      </div>

      <div className="flex gap-2 mb-4">
        <div className="flex-1">
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Colonnes
          </div>
          <input
            type="number"
            min="1"
            max="20"
            value={cols}
            onChange={(e) => redimensionner(rows, Math.max(1, Math.min(20, parseInt(e.target.value, 10) || 1)))}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
          />
        </div>
        <div className="flex-1">
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Lignes
          </div>
          <input
            type="number"
            min="1"
            max="20"
            value={rows}
            onChange={(e) => redimensionner(Math.max(1, Math.min(20, parseInt(e.target.value, 10) || 1)), cols)}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
          />
        </div>
      </div>

      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
        Affectation des cases (case vide = rien à cet endroit)
      </div>

      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mb-2">
        {cols > 6 ? "Fais défiler horizontalement pour voir toutes les colonnes →" : ""}
      </div>
      <div className="overflow-x-auto mb-4 -mx-1 px-1">
        <div className="space-y-1.5" style={{ width: "fit-content" }}>
          {lignes.map((r) => (
            <div key={r} className="flex gap-1.5">
              {colonnes.map((c) => (
                <select
                  key={c}
                  value={cells[`${r}-${c}`] || ""}
                  onChange={(e) => changerCellule(r, c, e.target.value)}
                  style={{ borderColor: `${COLORS.vert}33`, fontSize: 10, width: 64 }}
                  className="border rounded-md px-1 py-1.5 shrink-0"
                >
                  <option value="">— Vide —</option>
                  {RAYONS.map((rn) => (
                    <option key={rn} value={rn}>
                      {rn}
                    </option>
                  ))}
                </select>
              ))}
            </div>
          ))}
        </div>
      </div>

      {message && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-3">
          {message}
        </div>
      )}

      <div className="flex gap-2">
        <button onClick={reinitialiser} style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }} className="flex-1 border rounded-lg py-2 text-sm font-medium">
          Réinitialiser (auto)
        </button>
        <button onClick={enregistrer} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2 text-sm font-medium">
          Enregistrer
        </button>
      </div>
    </div>
  );
}

function RayonGroupsManager({ rayonGroups, saveRayonGroups }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [nom, setNom] = useState("");
  const [rayonsChoisis, setRayonsChoisis] = useState([]);
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  const resetForm = () => {
    setNom("");
    setRayonsChoisis([]);
    setEditingId(null);
  };

  const ouvrirNouveau = () => {
    resetForm();
    setShowForm(true);
    setError("");
    setMessage("");
  };

  const ouvrirEdition = (groupe) => {
    setNom(groupe.nom);
    setRayonsChoisis(groupe.rayons);
    setEditingId(groupe.id);
    setShowForm(true);
    setError("");
    setMessage("");
  };

  const toggleRayon = (r) => {
    setRayonsChoisis((prev) => (prev.includes(r) ? prev.filter((x) => x !== r) : [...prev, r]));
  };

  const enregistrer = async () => {
    const nomTrim = nom.trim();
    if (!nomTrim || rayonsChoisis.length === 0) {
      setError("Donne un nom au groupe et choisis au moins un rayon.");
      return;
    }
    setError("");
    if (editingId) {
      const next = rayonGroups.map((g) => (g.id === editingId ? { ...g, nom: nomTrim, rayons: rayonsChoisis } : g));
      await saveRayonGroups(next);
      setMessage(`Groupe « ${nomTrim} » mis à jour.`);
    } else {
      const groupe = { id: uid(), nom: nomTrim, rayons: rayonsChoisis };
      await saveRayonGroups([...rayonGroups, groupe]);
      setMessage(`Groupe « ${nomTrim} » créé.`);
    }
    resetForm();
    setShowForm(false);
    setTimeout(() => setMessage(""), 3000);
  };

  const supprimer = async (id) => {
    await saveRayonGroups(rayonGroups.filter((g) => g.id !== id));
  };

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Regroupe plusieurs rayons ensemble pour créer une tâche sur tous ces rayons d'un coup, depuis l'onglet
        Tâches.
      </div>

      {!showForm ? (
        <button
          onClick={ouvrirNouveau}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mb-4"
        >
          <Plus size={16} /> Créer un groupe
        </button>
      ) : (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-4">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              {editingId ? "Modifier le groupe" : "Nouveau groupe"}
            </div>
            <button onClick={() => setShowForm(false)}>
              <X size={16} />
            </button>
          </div>

          <input
            value={nom}
            onChange={(e) => setNom(e.target.value)}
            placeholder="Nom du groupe (ex: Épicerie sucrée)"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
          />

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Rayons du groupe
          </div>
          <div className="flex flex-wrap gap-1.5 mb-3">
            {RAYONS.map((r) => (
              <button
                key={r}
                type="button"
                onClick={() => toggleRayon(r)}
                style={{
                  background: rayonsChoisis.includes(r) ? COLORS.vert : "transparent",
                  color: rayonsChoisis.includes(r) ? "#fff" : COLORS.ardoise,
                  borderColor: `${COLORS.vert}55`,
                }}
                className="border rounded-full px-2.5 py-1 text-xs"
              >
                {r}
              </button>
            ))}
          </div>

          {error && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
              <AlertTriangle size={12} /> {error}
            </div>
          )}

          <button onClick={enregistrer} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            {editingId ? "Enregistrer les modifications" : "Créer le groupe"}
          </button>
        </div>
      )}

      {message && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-3">
          {message}
        </div>
      )}

      {rayonGroups.length === 0 && !showForm && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucun groupe de rayons pour l'instant.
        </div>
      )}

      {rayonGroups.map((g) => (
        <Etiquette key={g.id} accent={COLORS.vert} className="mb-2 p-3">
          <div className="flex items-center justify-between mb-1">
            <span style={{ color: COLORS.ardoise }} className="text-sm font-medium">
              {g.nom}
            </span>
            <div className="flex gap-2">
              <button onClick={() => ouvrirEdition(g)} className="opacity-60 hover:opacity-100">
                <Pencil size={14} color={COLORS.vert} />
              </button>
              <button onClick={() => supprimer(g.id)} className="opacity-40 hover:opacity-100">
                <Trash2 size={14} color={COLORS.tomate} />
              </button>
            </div>
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
            {g.rayons.join(", ")}
          </div>
        </Etiquette>
      ))}
    </div>
  );
}

function TGUpdateScreen({ rayonTG, me, products, saveProducts, tasks, saveTasks, onExit }) {
  const [step, setStep] = useState("confirm"); // "confirm" | "scan"
  const videoRef = useRef(null);
  const controlsRef = useRef(null);
  const pausedRef = useRef(false);
  const productsRef = useRef(products);
  const [cameraSupported, setCameraSupported] = useState(true);
  const [cameraError, setCameraError] = useState("");
  const [manualCode, setManualCode] = useState("");
  const [draft, setDraft] = useState(null); // { nom, reference }
  const [flashNotice, setFlashNotice] = useState("");
  const [sessionCount, setSessionCount] = useState(0);

  useEffect(() => {
    productsRef.current = products;
  }, [products]);

  const produitsActuels = products.filter((p) => getProductRayons(p).includes(rayonTG));

  const confirmerReset = async () => {
    const next = products.map((p) => {
      if (!getProductRayons(p).includes(rayonTG)) return p;
      const restants = getProductRayons(p).filter((r) => r !== rayonTG);
      return { ...p, rayons: restants.length > 0 ? restants : ["Général"] };
    });
    await saveProducts(next);
    setStep("scan");
  };

  const handleCode = useCallback((code) => {
    if (pausedRef.current) return;
    pausedRef.current = true;
    const trimmed = code.trim();
    const produit = productsRef.current.find((p) => p.reference && p.reference.trim() === trimmed);
    if (produit) {
      setDraft({ nom: produit.nom, reference: trimmed, existant: true });
    } else {
      setDraft({ nom: "", reference: trimmed, existant: false });
    }
  }, []);

  useEffect(() => {
    if (step !== "scan") return;
    let cancelled = false;

    async function start() {
      if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
        setCameraSupported(false);
        return;
      }
      try {
        const reader = new BrowserMultiFormatReader();
        const controls = await demarrerScan(reader, videoRef.current, (result) => {
          if (cancelled || pausedRef.current) return;
          if (result) handleCode(result.getText());
        });
        if (cancelled) {
          controls.stop();
          return;
        }
        controlsRef.current = controls;
      } catch (e) {
        setCameraError(erreurCamera(e));
        setCameraSupported(false);
      }
    }

    start();
    return () => {
      cancelled = true;
      if (controlsRef.current) controlsRef.current.stop();
    };
  }, [handleCode, step]);

  const submitManualCode = () => {
    if (!manualCode.trim()) return;
    handleCode(manualCode.trim());
    setManualCode("");
  };

  const annulerDraft = () => {
    setDraft(null);
    pausedRef.current = false;
  };

  const confirmerAjout = async () => {
    if (!draft || !draft.nom.trim()) return;
    const currentProducts = productsRef.current;
    if (draft.existant) {
      const next = currentProducts.map((p) => {
        if (!(p.reference && p.reference.trim() === draft.reference)) return p;
        const rayonsActuels = getProductRayons(p);
        if (rayonsActuels.includes(rayonTG)) return p;
        return { ...p, rayons: [...rayonsActuels, rayonTG] };
      });
      await saveProducts(next);
    } else {
      const nouveauProduit = {
        id: uid(),
        nom: draft.nom.trim(),
        rayons: [rayonTG],
        reference: draft.reference,
        origine: "",
        allergenes: "",
        description: "",
        dlc: "",
        addedBy: me.name,
        history: [],
      };
      await saveProducts([...currentProducts, nouveauProduit]);
    }
    setFlashNotice(`✓ ${draft.nom.trim()} ajouté à ${rayonTG}`);
    setTimeout(() => setFlashNotice(""), 1200);
    setSessionCount((c) => c + 1);
    setDraft(null);
    pausedRef.current = false;
  };

  if (step === "confirm") {
    return (
      <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
        <style>{FONT_IMPORT}</style>
        <div style={{ background: COLORS.tomate }} className="px-4 pt-4 pb-3 flex items-center justify-between">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold text-white">
            Mettre à jour {rayonTG}
          </div>
          <button onClick={onExit} className="text-white">
            <X size={22} />
          </button>
        </div>
        <div className="flex-1 flex flex-col items-center justify-center p-6">
          <AlertTriangle size={32} color={COLORS.tomate} className="mb-3" />
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1 text-center">
            Réinitialiser {rayonTG} ?
          </div>
          <div style={{ color: COLORS.ardoise, maxWidth: 320 }} className="text-xs opacity-60 mb-5 text-center">
            {produitsActuels.length} produit{produitsActuels.length > 1 ? "s" : ""} actuellement sur {rayonTG} sera
            {produitsActuels.length > 1 ? "ont" : ""} retiré{produitsActuels.length > 1 ? "s" : ""} de ce rayon (sans
            être supprimé{produitsActuels.length > 1 ? "s" : ""}). Tu pourras ensuite scanner les nouveaux produits.
          </div>
          <button
            onClick={confirmerReset}
            style={{ background: COLORS.tomate, maxWidth: 320 }}
            className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-2"
          >
            Réinitialiser et commencer le scan
          </button>
          <button onClick={onExit} style={{ color: COLORS.ardoise, maxWidth: 320 }} className="w-full text-xs opacity-60 py-2">
            Annuler
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="fixed inset-0 z-40 flex flex-col" style={{ background: COLORS.creme }}>
      <style>{FONT_IMPORT}</style>
      <div style={{ background: COLORS.vert }} className="px-4 pt-4 pb-3 flex items-center justify-between">
        <div className="text-white">
          <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold">
            {rayonTG} — Scan
          </div>
          <div className="text-xs opacity-90">
            {sessionCount} produit{sessionCount > 1 ? "s" : ""} ajouté{sessionCount > 1 ? "s" : ""}
          </div>
        </div>
        <button onClick={onExit} className="text-white text-sm font-medium">
          Terminer
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-4">
        <div style={{ display: draft ? "none" : "block" }}>
          {cameraSupported ? (
            <div style={{ background: "#000", borderRadius: 12, overflow: "hidden", aspectRatio: "4 / 3" }} className="relative mb-3">
              <video ref={videoRef} muted playsInline className="w-full h-full object-cover" />
              <div
                className="absolute inset-x-8 top-1/2 -translate-y-1/2 border-2 rounded-lg"
                style={{ borderColor: COLORS.moutarde, height: 70 }}
              />
              {flashNotice && (
                <div
                  style={{ background: "rgba(0,150,100,0.85)" }}
                  className="absolute inset-x-0 bottom-0 text-white text-sm text-center py-2"
                >
                  {flashNotice}
                </div>
              )}
            </div>
          ) : (
            <div
              style={{ background: `${COLORS.tomate}18`, color: COLORS.ardoise }}
              className="rounded-lg p-3 mb-3 text-xs flex items-start gap-2"
            >
              <CameraOff size={16} color={COLORS.tomate} className="shrink-0 mt-0.5" />
              <div>{cameraError || "Le scan caméra n'est pas disponible sur ce navigateur/appareil."}</div>
            </div>
          )}

          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Ou saisis le code manuellement
          </div>
          <div className="flex gap-2">
            <input
              value={manualCode}
              onChange={(e) => setManualCode(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && submitManualCode()}
              placeholder="Ex: 3245678901234"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="flex-1 border rounded-lg px-3 py-2 text-sm outline-none"
            />
            <button onClick={submitManualCode} style={{ background: COLORS.vert }} className="text-white rounded-lg px-4 text-sm font-medium">
              OK
            </button>
          </div>
        </div>

        {draft && (
          <div style={{ background: COLORS.card }} className="rounded-2xl p-4 shadow-sm">
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              Code scanné : {draft.reference}
              {draft.existant && (
                <span style={{ color: COLORS.vertClair }} className="ml-1 font-medium">
                  · produit déjà connu
                </span>
              )}
            </div>

            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Nom du produit
            </div>
            <input
              value={draft.nom}
              onChange={(e) => setDraft({ ...draft, nom: e.target.value })}
              placeholder="Nom du produit…"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
              autoFocus
              disabled={draft.existant}
            />

            <div className="flex gap-2">
              <button
                onClick={annulerDraft}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.ardoise }}
                className="flex-1 border rounded-lg py-2 text-sm font-medium"
              >
                Annuler
              </button>
              <button
                onClick={confirmerAjout}
                disabled={!draft.nom.trim()}
                style={{ background: COLORS.vert, opacity: !draft.nom.trim() ? 0.5 : 1 }}
                className="flex-1 text-white rounded-lg py-2 text-sm font-medium"
              >
                {draft.existant ? "Ajouter à " + rayonTG : "Créer et ajouter"}
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

class ErrorBoundary extends React.Component {
  constructor(props) {
    super(props);
    this.state = { error: null };
  }
  static getDerivedStateFromError(error) {
    return { error };
  }
  render() {
    if (this.state.error) {
      return (
        <div style={{ background: COLORS.creme, padding: 16, borderRadius: 12, border: `1px solid ${COLORS.tomate}55` }}>
          <div style={{ color: COLORS.tomate, fontFamily: "'Poppins', sans-serif" }} className="text-sm font-bold mb-2">
            Erreur technique — envoie cette capture à Allan
          </div>
          <div style={{ color: COLORS.ardoise, whiteSpace: "pre-wrap", fontFamily: "monospace" }} className="text-xs">
            {String(this.state.error && this.state.error.message)}
            {"\n\n"}
            {String(this.state.error && this.state.error.stack)}
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

function TGManager({ me, products, saveProducts, tasks, saveTasks, rayonsVersion, saveRayonsList }) {
  const [tgOuvert, setTgOuvert] = useState(null);
  const [showCreate, setShowCreate] = useState(false);
  const [nouveauNom, setNouveauNom] = useState("");
  const [erreurCreation, setErreurCreation] = useState("");
  const tgRayons = RAYONS.filter((r) => r.toUpperCase().startsWith("TG"));

  const prochainNumero = () => {
    const numeros = tgRayons
      .map((r) => parseInt(r.replace(/^TG/i, "").trim(), 10))
      .filter((n) => !isNaN(n));
    return numeros.length > 0 ? Math.max(...numeros) + 1 : 1;
  };

  const ouvrirCreation = () => {
    setNouveauNom(`TG${prochainNumero()}`);
    setErreurCreation("");
    setShowCreate(true);
  };

  const creerTG = async () => {
    const nom = nouveauNom.trim();
    if (!nom) {
      setErreurCreation("Donne un nom à la TG.");
      return;
    }
    if (!nom.toUpperCase().startsWith("TG")) {
      setErreurCreation("Le nom doit commencer par « TG » pour apparaître dans cette liste.");
      return;
    }
    if (RAYONS.some((r) => r.toLowerCase() === nom.toLowerCase())) {
      setErreurCreation("Ce rayon existe déjà.");
      return;
    }
    await saveRayonsList([...RAYONS, nom]);
    setShowCreate(false);
    setNouveauNom("");
    setErreurCreation("");
  };

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Choisis une tête de gondole à mettre à jour : ses produits actuels seront retirés, puis tu scannes les
        nouveaux.
      </div>

      {!showCreate ? (
        <button
          onClick={ouvrirCreation}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mb-4"
        >
          <Plus size={16} /> Créer une TG
        </button>
      ) : (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-4">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              Nouvelle TG
            </div>
            <button onClick={() => setShowCreate(false)}>
              <X size={16} />
            </button>
          </div>
          <input
            value={nouveauNom}
            onChange={(e) => setNouveauNom(e.target.value)}
            placeholder="Ex: TG3"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
            autoFocus
          />
          {erreurCreation && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
              <AlertTriangle size={12} /> {erreurCreation}
            </div>
          )}
          <button onClick={creerTG} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Créer
          </button>
        </div>
      )}

      {tgRayons.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune TG pour l'instant — crée-en une ci-dessus.
        </div>
      )}

      {tgRayons.map((tg) => {
        const count = products.filter((p) => getProductRayons(p).includes(tg)).length;
        return (
          <button
            key={tg}
            onClick={() => setTgOuvert(tg)}
            style={{ background: COLORS.card, border: "1px solid #EBEBEB" }}
            className="w-full rounded-xl p-4 mb-2 flex items-center justify-between text-left"
          >
            <div>
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                {tg}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                {count} produit{count > 1 ? "s" : ""} actuellement
              </div>
            </div>
            <ScanLine size={18} color={COLORS.vert} />
          </button>
        );
      })}

      {tgOuvert && (
        <TGUpdateScreen
          rayonTG={tgOuvert}
          me={me}
          products={products}
          saveProducts={saveProducts}
          tasks={tasks}
          saveTasks={saveTasks}
          onExit={() => setTgOuvert(null)}
        />
      )}
    </div>
  );
}

function DemandesManager({ demandes, saveDemandes }) {
  const [voirTraitees, setVoirTraitees] = useState(false);
  const liste = demandes.filter((d) => (voirTraitees ? d.traitee : !d.traitee));

  const basculer = (id) => saveDemandes(demandes.map((d) => (d.id === id ? { ...d, traitee: !d.traitee } : d)));
  const supprimer = (id) => saveDemandes(demandes.filter((d) => d.id !== id));

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Demandes de modification envoyées par l'équipe depuis leur profil.
      </div>
      <div className="flex gap-2 mb-4">
        {[
          { v: false, label: "À traiter" },
          { v: true, label: "Traitées" },
        ].map((o) => (
          <button
            key={o.label}
            onClick={() => setVoirTraitees(o.v)}
            style={{
              background: voirTraitees === o.v ? COLORS.vert : "transparent",
              color: voirTraitees === o.v ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.vert}55`,
            }}
            className="flex-1 border rounded-full py-1.5 text-xs font-medium"
          >
            {o.label} ({demandes.filter((d) => !!d.traitee === o.v).length})
          </button>
        ))}
      </div>
      {liste.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune demande {voirTraitees ? "traitée" : "en attente"}.
        </div>
      )}
      {liste.map((d) => (
        <Etiquette key={d.id} accent={d.traitee ? COLORS.vertClair : COLORS.moutarde} className="mb-2 p-3">
          <div className="flex items-center justify-between mb-1">
            <span style={{ color: COLORS.vert }} className="text-sm font-medium">
              {d.auteur}
            </span>
            <span style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
              {new Date(d.createdAt).toLocaleString("fr-FR", { day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit" })}
            </span>
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-sm mb-2 whitespace-pre-wrap">
            {d.message}
          </div>
          <div className="flex gap-2">
            <button
              onClick={() => basculer(d.id)}
              style={{ background: d.traitee ? COLORS.card : COLORS.vert, color: d.traitee ? COLORS.ardoise : "#fff", border: d.traitee ? "1px solid #EBEBEB" : "none" }}
              className="flex-1 rounded-lg py-1.5 text-xs font-medium"
            >
              {d.traitee ? "Remettre à traiter" : "Marquer comme traitée"}
            </button>
            <button onClick={() => supprimer(d.id)} className="px-3 opacity-50" aria-label="Supprimer">
              <Trash2 size={15} color={COLORS.tomate} />
            </button>
          </div>
        </Etiquette>
      ))}
    </div>
  );
}

function InventaireAssignePopup({ me, inventaires, saveInventaires, onEnterInventoryMode }) {
  const [ignores, setIgnores] = useState(() => {
    try {
      return JSON.parse(sessionStorage.getItem("inventairePopupIgnores") || "[]");
    } catch (e) {
      return [];
    }
  });
  const [message, setMessage] = useState("");

  const iv = (inventaires || []).find(
    (x) =>
      x.status === "assigné" &&
      x.assignedTo &&
      x.assignedTo.toLowerCase() === me.name.toLowerCase() &&
      !ignores.includes(x.id)
  );
  if (!iv) return null;

  const plusTard = () => {
    const next = [...ignores, iv.id];
    setIgnores(next);
    try {
      sessionStorage.setItem("inventairePopupIgnores", JSON.stringify(next));
    } catch (e) {}
  };

  const ouvrir = async () => {
    setMessage("");
    const autreEnCours = (inventaires || []).find((x) => x.status === "en cours" && x.id !== iv.id);
    if (autreEnCours) {
      setMessage(`Un autre inventaire (${autreEnCours.rayon}) est déjà en cours. Termine-le ou demande au chef de l'annuler.`);
      return;
    }
    await saveInventaires(
      inventaires.map((x) =>
        x.id === iv.id ? { ...x, status: "en cours", dateDebut: new Date().toISOString(), startedBy: me.name } : x
      )
    );
    onEnterInventoryMode();
  };

  return (
    <div
      className="fixed inset-0 flex items-center justify-center p-4"
      style={{ background: "rgba(38,36,33,0.7)", zIndex: 80 }}
    >
      <div
        style={{ background: COLORS.creme, borderRadius: 20, maxWidth: 380 }}
        className="w-full p-6 shadow-2xl text-center"
      >
        <ClipboardList size={36} color={COLORS.moutarde} className="mx-auto mb-3" />
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-2">
          Inventaire à faire
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-sm mb-1">
          {iv.assignedBy || "Le chef"} t'a assigné l'inventaire :
        </div>
        <div style={{ color: COLORS.moutarde }} className="text-base font-bold mb-5">
          {iv.rayon === "Tous" ? "Tous les rayons" : iv.rayon}
        </div>
        <button
          onClick={ouvrir}
          style={{ background: COLORS.moutarde }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-2"
        >
          Ouvrir l'inventaire
        </button>
        <button
          onClick={plusTard}
          style={{ color: COLORS.ardoise, border: "1px solid #EBEBEB" }}
          className="w-full rounded-lg py-2.5 text-sm font-medium"
        >
          Plus tard
        </button>
        {message && (
          <div style={{ color: COLORS.tomate }} className="text-xs mt-3">
            {message}
          </div>
        )}
      </div>
    </div>
  );
}

function InventaireAssigneBanner({ me, inventaires, saveInventaires, onEnterInventoryMode }) {
  const [message, setMessage] = useState("");
  const mesInventaires = (inventaires || []).filter(
    (iv) =>
      iv.assignedTo &&
      iv.assignedTo.toLowerCase() === me.name.toLowerCase() &&
      (iv.status === "assigné" || iv.status === "en cours")
  );
  if (mesInventaires.length === 0) return null;

  const ouvrir = async (iv) => {
    setMessage("");
    const autreEnCours = (inventaires || []).find((x) => x.status === "en cours" && x.id !== iv.id);
    if (autreEnCours) {
      setMessage(`Un autre inventaire (${autreEnCours.rayon}) est déjà en cours. Termine-le ou demande au chef de l'annuler.`);
      return;
    }
    if (iv.status === "assigné") {
      await saveInventaires(
        inventaires.map((x) =>
          x.id === iv.id ? { ...x, status: "en cours", dateDebut: new Date().toISOString(), startedBy: me.name } : x
        )
      );
    }
    onEnterInventoryMode();
  };

  return (
    <div className="mb-4">
      {mesInventaires.map((iv) => (
        <div
          key={iv.id}
          style={{ background: `${COLORS.moutarde}18`, borderLeft: `4px solid ${COLORS.moutarde}` }}
          className="rounded-xl p-3 mb-2"
        >
          <div className="flex items-center gap-2 mb-1">
            <ClipboardList size={16} color={COLORS.moutarde} />
            <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold">
              Inventaire à faire — {iv.rayon === "Tous" ? "Tous les rayons" : iv.rayon}
            </div>
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
            Assigné par {iv.assignedBy || "le chef"}
            {iv.status === "en cours" ? " · en cours" : ""}
          </div>
          <button
            onClick={() => ouvrir(iv)}
            style={{ background: COLORS.moutarde }}
            className="w-full text-white rounded-lg py-2 text-sm font-medium"
          >
            {iv.status === "en cours" ? "Reprendre l'inventaire" : "Ouvrir l'inventaire"}
          </button>
        </div>
      ))}
      {message && (
        <div style={{ color: COLORS.tomate }} className="text-xs">
          {message}
        </div>
      )}
    </div>
  );
}

function InventairesAssignManager({ me, employees, inventaires, saveInventaires }) {
  const [rayon, setRayon] = useState("Tous");
  const [personne, setPersonne] = useState("");
  const [notice, setNotice] = useState("");

  const assignes = (inventaires || []).filter((iv) => iv.assignedTo && (iv.status === "assigné" || iv.status === "en cours"));

  const assigner = async () => {
    setNotice("");
    if (!personne) {
      setNotice("Choisis une personne.");
      return;
    }
    const nouvelle = {
      id: uid(),
      rayon,
      dateDebut: null,
      dateFin: null,
      startedBy: personne,
      assignedTo: personne,
      assignedBy: me.name,
      assignedAt: new Date().toISOString(),
      status: "assigné",
      counts: {},
    };
    await saveInventaires([...(inventaires || []), nouvelle]);
    sendPushNotification({
      title: "📋 Inventaire à faire",
      body: `${me.name} t'a assigné l'inventaire : ${rayon === "Tous" ? "tous les rayons" : rayon}`,
      targetNames: [personne],
      url: "/",
    });
    setNotice(`Inventaire assigné à ${personne} ✓`);
  };

  const annuler = (id) => saveInventaires(inventaires.filter((iv) => iv.id !== id));

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Assigne un inventaire à quelqu'un : il apparaît dans ses tâches, et à l'ouverture le mode inventaire remplace son mode actuel.
      </div>

      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-4">
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
          Rayon à compter
        </div>
        <select
          value={rayon}
          onChange={(e) => setRayon(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
        >
          <option value="Tous">Tous les rayons</option>
          {RAYONS.map((r) => (
            <option key={r} value={r}>
              {r}
            </option>
          ))}
        </select>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
          Assigner à
        </div>
        <select
          value={personne}
          onChange={(e) => setPersonne(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 mb-3 text-sm"
        >
          <option value="">— Choisir —</option>
          {employees.filter(estVisible).map((e) => (
            <option key={e.id || e.name} value={e.name}>
              {e.name}
            </option>
          ))}
        </select>
        <button onClick={assigner} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium">
          Assigner l'inventaire
        </button>
        {notice && (
          <div style={{ color: COLORS.vert }} className="text-xs mt-2">
            {notice}
          </div>
        )}
      </div>

      <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
        Inventaires assignés
      </div>
      {assignes.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucun inventaire assigné en ce moment.
        </div>
      )}
      {assignes.map((iv) => (
        <Etiquette key={iv.id} accent={iv.status === "en cours" ? COLORS.moutarde : COLORS.vert} className="mb-2 p-3">
          <div className="flex items-center justify-between">
            <div>
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                {iv.rayon === "Tous" ? "Tous les rayons" : iv.rayon} → {iv.assignedTo}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                {iv.status === "en cours" ? "En cours" : "En attente d'ouverture"}
              </div>
            </div>
            <button onClick={() => annuler(iv.id)} aria-label="Annuler l'inventaire">
              <Trash2 size={15} color={COLORS.tomate} />
            </button>
          </div>
        </Etiquette>
      ))}
    </div>
  );
}

function exportSauvegardeExcel(products, tasks, inventaires) {
  const wb = XLSX.utils.book_new();
  const ajouter = (nom, lignes, vide) => {
    const ws = XLSX.utils.json_to_sheet(lignes.length > 0 ? lignes : [vide]);
    XLSX.utils.book_append_sheet(wb, ws, nom);
  };

  ajouter(
    "Produits",
    products.map((p) => ({
      Nom: p.nom || "",
      Rayons: getProductRayons(p).join(", "),
      Référence: p.reference || "",
      Quantité: p.quantite || "",
      DDM: (p.ddms || []).map((d) => `${d.date}${d.qte ? ` (x${d.qte})` : ""}`).join(" ; "),
      DLC: p.dlc || "",
      Origine: p.origine || "",
      Allergènes: p.allergenes || "",
      Description: p.description || "",
      Antivol: p.antivol ? "Oui" : "",
      Alerte: p.alerte && p.alerte.active ? p.alerte.message : "",
      "À compléter": p.aCompleter ? "Oui" : "",
      "Ajouté par": p.addedBy || "",
    })),
    { Nom: "(aucun produit)" }
  );

  ajouter(
    "Tâches",
    tasks.map((t) => ({
      Rayon: t.rayon || "",
      Tâche: t.label || "",
      Type: t.type === "periodique" ? "Récurrente" : "Ponctuelle",
      Date: t.type === "periodique" ? "" : t.date || "",
      Fréquence: t.type === "periodique" ? (t.frequency === "quotidien" ? "Tous les jours" : (t.daysOfWeek || []).join(", ")) : "",
      Heure: t.heure || "",
      Priorité: t.priorite ? "Oui" : "",
      "Assignée à": (t.assignedTo || []).join(", "),
    })),
    { Tâche: "(aucune tâche)" }
  );

  ajouter(
    "Inventaires",
    inventaires.map((iv) => ({
      Rayon: iv.rayon || "",
      Statut: iv.status || "",
      Début: iv.dateDebut ? new Date(iv.dateDebut).toLocaleString("fr-FR") : "",
      Fin: iv.dateFin ? new Date(iv.dateFin).toLocaleString("fr-FR") : "",
      "Fait par": iv.startedBy || "",
      "Assigné à": iv.assignedTo || "",
      "Produits comptés": Object.values(iv.counts || {}).filter((v) => v !== undefined && v !== "").length,
    })),
    { Rayon: "(aucun inventaire)" }
  );

  const parId = {};
  products.forEach((p) => (parId[p.id] = p));
  const detail = [];
  inventaires.forEach((iv) => {
    Object.entries(iv.counts || {}).forEach(([pid, qte]) => {
      if (qte === undefined || qte === "") return;
      const prod = parId[pid];
      detail.push({
        Inventaire: `${iv.rayon || ""} — ${iv.dateFin ? new Date(iv.dateFin).toLocaleDateString("fr-FR") : iv.status || ""}`,
        Produit: prod ? prod.nom : "(produit supprimé)",
        Référence: prod ? prod.reference || "" : "",
        "Quantité comptée": qte,
      });
    });
  });
  ajouter("Inventaires - détail", detail, { Inventaire: "(aucun comptage)" });

  XLSX.writeFile(wb, `sauvegarde-myepicerie-${todayKey()}.xlsx`);
}

// ──────────────────────────────────────────────
// Contrôle des DDM : produits dont la date approche
// ──────────────────────────────────────────────
function datesDdmProduit(p) {
  const liste = (p.ddms || []).filter((d) => d.date).map((d) => ({ date: d.date, qte: d.qte }));
  if (liste.length === 0 && p.dlc) liste.push({ date: p.dlc, qte: "" });
  return liste;
}

function DdmManager({ me, products, saveProducts, tasks, saveTasks, casse, saveCasse }) {
  const [horizon, setHorizon] = useState(7);
  const estGestionnaire = me.role === "Chef" || me.role === "Second";
  const [message, setMessage] = useState("");
  const today = todayKey();
  const lignes = [];
  products.forEach((p) => {
    datesDdmProduit(p).forEach((d) => {
      const reste = joursRestants(d.date, today);
      if (reste <= horizon) lignes.push({ produit: p, date: d.date, qte: d.qte, reste });
    });
  });
  lignes.sort((a, b) => a.reste - b.reste);
  const tacheExiste = (l) =>
    tasks.some((t) => t.ddmProduitId === l.produit.id && t.ddmDate === l.date && t.date === today);
  const nouvelleTache = (l) => ({
    id: uid(),
    rayon: getProductRayons(l.produit)[0] || "Général",
    label: `Contrôle DDM : ${l.produit.nom} (${l.date.split("-").reverse().join("/")}${l.qte ? `, ${l.qte} pcs` : ""})`,
    type: "occasionnelle",
    date: today,
    heure: null,
    assignedTo: [],
    ddmProduitId: l.produit.id,
    ddmDate: l.date,
    createdAt: new Date().toISOString(),
  });
  const creer = async (liste) => {
    const aCreer = liste.filter((l) => !tacheExiste(l));
    if (aCreer.length === 0) {
      setMessage("Toutes les tâches existent déjà pour aujourd'hui.");
      return;
    }
    await saveTasks([...tasks, ...aCreer.map(nouvelleTache)]);
    setMessage(`${aCreer.length} tâche${aCreer.length > 1 ? "s" : ""} créée${aCreer.length > 1 ? "s" : ""} pour aujourd'hui.`);
  };
  const retirer = async (l) => {
    const defaut = l.qte ? String(l.qte) : "1";
    const rep = window.prompt(`Quantité retirée pour « ${l.produit.nom} » (DDM ${l.date.split("-").reverse().join("/")}) ?`, defaut);
    if (rep === null) return;
    const n = Number(String(rep).replace(",", "."));
    if (!(n > 0)) return;
    await saveCasse([
      {
        id: uid(),
        produitId: l.produit.id,
        nom: l.produit.nom,
        rayon: getProductRayons(l.produit)[0] || "",
        qte: n,
        motif: "Périmé",
        date: today,
        by: me.name,
        createdAt: new Date().toISOString(),
      },
      ...(casse || []),
    ]);
    const restant = (l.produit.ddms || []).filter((d) => d.date !== l.date);
    const premiere = restant.map((d) => d.date).sort()[0] || "";
    await saveProducts(
      products.map((p) => (p.id === l.produit.id ? { ...p, ddms: restant, dlc: premiere } : p))
    );
    setMessage(`${n} × ${l.produit.nom} retiré(s) et noté(s) en casse.`);
  };
  const couleur = (reste) => (reste < 0 ? COLORS.tomate : reste <= 2 ? COLORS.moutarde : COLORS.vertClair);
  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Produits dont la DDM (ou DLC) est dépassée ou approche. Touche « Retiré » quand tu les sors du rayon.
      </div>
      <div className="flex gap-2 mb-3">
        {[3, 7, 14, 30].map((h) => (
          <button
            key={h}
            onClick={() => setHorizon(h)}
            style={{
              background: horizon === h ? COLORS.vert : "transparent",
              color: horizon === h ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.vert}55`,
            }}
            className="flex-1 border rounded-full py-1.5 text-xs font-medium"
          >
            {h} jours
          </button>
        ))}
      </div>
      {estGestionnaire && lignes.length > 0 && (
        <button
          onClick={() => creer(lignes)}
          style={{ background: COLORS.vert }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-3"
        >
          Créer les {lignes.length} tâches de contrôle
        </button>
      )}
      {message && (
        <div style={{ color: COLORS.vert }} className="text-xs mb-3">
          {message}
        </div>
      )}
      {lignes.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-60 text-center py-8">
          Aucune DDM dans les {horizon} prochains jours.
        </div>
      )}
      <div className="space-y-2">
        {lignes.slice(0, 200).map((l, i) => (
          <div
            key={l.produit.id + l.date + i}
            style={{ background: COLORS.card, border: "1px solid #EBEBEB", borderLeft: `4px solid ${couleur(l.reste)}` }}
            className="rounded-xl p-3 flex items-center gap-3"
          >
            <div className="flex-1 min-w-0">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium truncate">
                {l.produit.nom}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                {getProductRayons(l.produit).join(", ") || "Sans rayon"} · {l.date.split("-").reverse().join("/")}
                {l.qte ? ` · ${l.qte} pcs` : ""}
              </div>
            </div>
            <div style={{ color: couleur(l.reste) }} className="text-xs font-semibold shrink-0">
              {l.reste < 0 ? `Périmé (${-l.reste} j)` : l.reste === 0 ? "Aujourd'hui" : `J-${l.reste}`}
            </div>
            <button onClick={() => retirer(l)} style={{ color: COLORS.tomate }} className="shrink-0 text-[11px] underline">
              Retiré
            </button>
            {estGestionnaire && (
              <button
                onClick={() => creer([l])}
                disabled={tacheExiste(l)}
                style={{ color: COLORS.vert, opacity: tacheExiste(l) ? 0.35 : 1 }}
                className="shrink-0"
                aria-label="Créer la tâche"
              >
                {tacheExiste(l) ? <Check size={18} /> : <Plus size={18} />}
              </button>
            )}
          </div>
        ))}
      </div>
      {lignes.length > 200 && (
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 text-center mt-3">
          200 premières lignes affichées sur {lignes.length}.
        </div>
      )}
    </div>
  );
}

// ──────────────────────────────────────────────
// Bilan de fin de journée / de la semaine
// ──────────────────────────────────────────────
function BilanManager({ me, employees, tasks, taskStatuses, manques, products }) {
  const [periode, setPeriode] = useState("jour");
  const [dateRef, setDateRef] = useState(todayKey());
  const [copie, setCopie] = useState("");
  if (me && me.role !== "Chef" && me.role !== "Second") return null;

  const jours = [];
  const nbJours = periode === "jour" ? 1 : 7;
  for (let i = 0; i < nbJours; i++) {
    const d = new Date(dateRef + "T00:00:00");
    d.setDate(d.getDate() - i);
    jours.push(dateKeyLocal(d));
  }
  const debut = jours[jours.length - 1];
  const fin = jours[0];

  let total = 0;
  let faites = 0;
  const parPersonne = {};
  const nonFaites = [];
  jours.forEach((j) => {
    const jour = dayOfWeekFromDateStr(j);
    tasks.forEach((t) => {
      if (!isTaskActiveToday(t, j, jour)) return;
      total++;
      const st = getTaskStatus(t, taskStatuses, j);
      if (st.done) {
        faites++;
        const qui = st.doneBy || "Non renseigné";
        parPersonne[qui] = (parPersonne[qui] || 0) + 1;
      } else {
        nonFaites.push({ label: t.label, rayon: t.rayon, date: j });
      }
    });
  });
  const pct = total > 0 ? Math.round((faites / total) * 100) : 0;
  const manquesPeriode = (manques || []).filter((m) => {
    const d = (m.createdAt || "").slice(0, 10);
    return d >= debut && d <= fin;
  });
  const alertes = products.filter((p) => produitAAlerte(p));
  const ddmProches = [];
  products.forEach((p) => {
    datesDdmProduit(p).forEach((d) => {
      if (joursRestants(d.date, todayKey()) <= 3) ddmProches.push(p.nom);
    });
  });
  const fr = (d) => d.split("-").reverse().join("/");
  const titre = periode === "jour" ? `Bilan du ${fr(fin)}` : `Bilan du ${fr(debut)} au ${fr(fin)}`;
  const classement = Object.entries(parPersonne).sort((a, b) => b[1] - a[1]);

  const texte = [
    `${titre} — Épicerie La Seyne`,
    `Tâches faites : ${faites}/${total} (${pct} %)`,
    classement.length ? "Par personne : " + classement.map(([n, c]) => `${n} ${c}`).join(", ") : "",
    nonFaites.length
      ? `Non faites (${nonFaites.length}) :\n` +
        nonFaites.slice(0, 25).map((t) => `- ${t.label}${periode === "semaine" ? ` (${fr(t.date)})` : ""}`).join("\n")
      : "Aucune tâche en retard.",
    `Manques signalés : ${manquesPeriode.length}`,
    manquesPeriode.length ? manquesPeriode.slice(0, 15).map((m) => `- ${m.label} (${m.rayon})`).join("\n") : "",
    `Produits sous alerte / antivol : ${alertes.length}`,
    `DDM à ≤ 3 jours : ${ddmProches.length}`,
  ]
    .filter(Boolean)
    .join("\n");

  const copier = async () => {
    try {
      await navigator.clipboard.writeText(texte);
      setCopie("Bilan copié.");
    } catch (e) {
      setCopie("Copie impossible, utilise Partager.");
    }
  };
  const partager = async () => {
    try {
      if (navigator.share) await navigator.share({ title: titre, text: texte });
      else await copier();
    } catch (e) {}
  };

  return (
    <div>
      <div className="flex gap-2 mb-3">
        {[
          ["jour", "Journée"],
          ["semaine", "Semaine (7 jours)"],
        ].map(([k, l]) => (
          <button
            key={k}
            onClick={() => setPeriode(k)}
            style={{
              background: periode === k ? COLORS.vert : "transparent",
              color: periode === k ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.vert}55`,
            }}
            className="flex-1 border rounded-full py-1.5 text-xs font-medium"
          >
            {l}
          </button>
        ))}
      </div>
      <input
        type="date"
        value={dateRef}
        onChange={(e) => setDateRef(e.target.value || todayKey())}
        style={{ borderColor: `${COLORS.vert}33` }}
        className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-3"
      />
      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
          {titre}
        </div>
        <div style={{ color: pct >= 80 ? COLORS.vertClair : pct >= 50 ? COLORS.moutarde : COLORS.tomate }} className="text-3xl font-bold">
          {pct} %
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
          {faites} tâche{faites > 1 ? "s" : ""} faite{faites > 1 ? "s" : ""} sur {total}
        </div>
        {classement.length > 0 && (
          <div className="mb-3">
            {classement.map(([n, c]) => (
              <div key={n} style={{ color: COLORS.ardoise }} className="text-xs flex justify-between py-0.5">
                <span>{n}</span>
                <span className="font-medium">{c}</span>
              </div>
            ))}
          </div>
        )}
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 space-y-0.5">
          <div>Manques signalés : {manquesPeriode.length}</div>
          <div>Produits sous alerte / antivol : {alertes.length}</div>
          <div>DDM à 3 jours ou moins : {ddmProches.length}</div>
        </div>
      </div>
      {nonFaites.length > 0 && (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
          <div style={{ color: COLORS.tomate }} className="text-sm font-medium mb-2">
            Tâches non faites ({nonFaites.length})
          </div>
          {nonFaites.slice(0, 40).map((t, i) => (
            <div key={i} style={{ color: COLORS.ardoise }} className="text-xs py-0.5">
              • {t.label} <span className="opacity-50">· {t.rayon}{periode === "semaine" ? ` · ${fr(t.date)}` : ""}</span>
            </div>
          ))}
        </div>
      )}
      <div className="flex gap-2">
        <button onClick={copier} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium">
          Copier
        </button>
        <button onClick={partager} style={{ background: COLORS.vertClair }} className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium">
          Partager
        </button>
      </div>
      {copie && (
        <div style={{ color: COLORS.vert }} className="text-xs mt-2">
          {copie}
        </div>
      )}
    </div>
  );
}

// ──────────────────────────────────────────────
// Sécurité : changement de mot de passe obligatoire, rappel de sauvegarde
// ──────────────────────────────────────────────
function ForcePasswordModal({ me, employees, saveEmployees, onDone, onLogout }) {
  const [p1, setP1] = useState("");
  const [p2, setP2] = useState("");
  const [err, setErr] = useState("");
  const [saving, setSaving] = useState(false);
  const valider = async () => {
    setErr("");
    if (p1.length < 5) return setErr("5 caractères minimum.");
    if (p1.trim().toLowerCase() === "testa") return setErr("Choisis un mot de passe différent de « testa ».");
    if (p1 !== p2) return setErr("Les deux mots de passe ne correspondent pas.");
    setSaving(true);
    const h = await hashPassword(p1);
    const ok = await saveEmployees(employees.map((e) => (e.name === me.name ? { ...e, pwdHash: h, mdpV: 1 } : e)));
    setSaving(false);
    onDone();
  };
  return (
    <div className="fixed inset-0 z-[90] flex items-center justify-center p-6" style={{ background: "rgba(34,34,34,0.7)" }}>
      <div style={{ background: COLORS.card }} className="rounded-2xl p-5 w-full max-w-sm">
        <div style={{ color: COLORS.ardoise }} className="text-base font-semibold mb-1">
          Choisis ton mot de passe
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 mb-4">
          Tu utilises le mot de passe provisoire. Choisis le tien pour protéger ton compte.
        </div>
        <input
          type="password"
          value={p1}
          onChange={(e) => setP1(e.target.value)}
          placeholder="Nouveau mot de passe"
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
        />
        <input
          type="password"
          value={p2}
          onChange={(e) => setP2(e.target.value)}
          placeholder="Confirme le mot de passe"
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
        />
        {err && (
          <div style={{ color: COLORS.tomate }} className="text-xs mb-2">
            {err}
          </div>
        )}
        <button
          onClick={valider}
          disabled={saving}
          style={{ background: COLORS.vert, opacity: saving ? 0.6 : 1 }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-2"
        >
          Enregistrer
        </button>
        <button onClick={onLogout} style={{ color: COLORS.ardoise }} className="w-full text-xs opacity-60 py-1">
          Se déconnecter
        </button>
      </div>
    </div>
  );
}

function BackupReminder({ me, products, tasks, inventaires }) {
  const [, setTick] = useState(0);
  if (!me || (me.role !== "Chef" && me.role !== "Second")) return null;
  let last = 0;
  try {
    last = Number(localStorage.getItem("lastBackupAt") || 0);
  } catch (e) {}
  const jours = last ? Math.floor((Date.now() - last) / 86400000) : null;
  if (jours !== null && jours < 7) return null;
  if (products.length === 0 && tasks.length === 0) return null;
  return (
    <div
      style={{ background: COLORS.moutarde, color: COLORS.ardoise }}
      className="fixed left-3 right-3 bottom-20 z-30 rounded-xl px-3 py-2 text-xs flex items-center gap-2 shadow-lg"
    >
      <Download size={14} className="shrink-0" />
      <span className="flex-1">
        {jours === null ? "Aucune sauvegarde faite sur cet appareil." : `Dernière sauvegarde il y a ${jours} jours.`}
      </span>
      <button
        onClick={() => {
          exportSauvegardeExcel(products, tasks, inventaires);
          try {
            localStorage.setItem("lastBackupAt", String(Date.now()));
          } catch (e) {}
          setTick((t) => t + 1);
        }}
        style={{ background: COLORS.ardoise, color: "#fff" }}
        className="rounded-lg px-3 py-1.5 font-medium shrink-0"
      >
        Sauvegarder
      </button>
    </div>
  );
}

// ──────────────────────────────────────────────
// Casse / retrait de produits
// ──────────────────────────────────────────────
const MOTIFS_CASSE = ["Périmé", "Abîmé", "Cassé", "Vol", "Autre"];

function CasseModal({ me, products, saveProducts, casse, saveCasse, onClose }) {
  const [mode, setMode] = useState("casse");
  const [seuilSaisi, setSeuilSaisi] = useState("");
  const [recherche, setRecherche] = useState("");
  const [produit, setProduit] = useState(null);
  const [qte, setQte] = useState("1");
  const [motif, setMotif] = useState("Périmé");
  const [scan, setScan] = useState(false);
  const [message, setMessage] = useState("");
  const resultats = recherche.trim().length >= 2 ? products.filter((p) => produitCorrespond(p, recherche)).slice(0, 8) : [];
  const detecte = (code) => {
    setScan(false);
    const p = products.find((x) => x.reference && x.reference.trim() === String(code).trim());
    if (p) {
      setProduit(p);
      setMessage("");
    } else setMessage(`Code ${code} introuvable dans les produits.`);
  };
  const validerStock = async () => {
    if (!produit) return;
    const q = String(qte).trim();
    const sv = String(seuilSaisi).trim();
    if (q === "" && sv === "") return;
    await saveProducts(
      products.map((p) =>
        p.id === produit.id
          ? { ...p, ...(q !== "" ? { quantite: q } : {}), ...(sv !== "" ? { seuilMin: Number(sv) } : {}) }
          : p
      )
    );
    setMessage(`Stock enregistré pour ${produit.nom}.`);
    setProduit(null);
    setRecherche("");
    setQte("");
    setSeuilSaisi("");
  };
  const valider = async () => {
    if (mode === "stock") return validerStock();
    const n = Number(String(qte).replace(",", "."));
    if (!produit || !(n > 0)) return;
    const entree = {
      id: uid(),
      produitId: produit.id,
      nom: produit.nom,
      rayon: getProductRayons(produit)[0] || "",
      qte: n,
      motif,
      date: todayKey(),
      by: me.name,
      createdAt: new Date().toISOString(),
    };
    await saveCasse([entree, ...(casse || [])]);
    setMessage(`${n} × ${produit.nom} enregistré (${motif}).`);
    setProduit(null);
    setRecherche("");
    setQte("1");
  };
  return (
    <div className="fixed inset-0 z-[60] flex items-end sm:items-center justify-center" style={{ background: "rgba(38,36,33,0.55)" }}>
      <div style={{ background: COLORS.card }} className="w-full max-w-md rounded-t-2xl sm:rounded-2xl p-4 max-h-[90vh] overflow-y-auto">
        <div className="flex items-center justify-between mb-3">
          <div style={{ color: COLORS.ardoise }} className="text-base font-semibold">
            {mode === "casse" ? "Casse / retrait" : "Saisie du stock"}
          </div>
          <button onClick={onClose} aria-label="Fermer">
            <X size={20} color={COLORS.ardoise} />
          </button>
        </div>
        <div className="flex gap-2 mb-3">
          {[
            ["casse", "Casse"],
            ["stock", "Stock"],
          ].map(([k, l]) => (
            <button
              key={k}
              onClick={() => {
                setMode(k);
                setQte(k === "casse" ? "1" : "");
                setMessage("");
              }}
              style={{
                background: mode === k ? COLORS.vert : "transparent",
                color: mode === k ? "#fff" : COLORS.ardoise,
                borderColor: `${COLORS.vert}55`,
              }}
              className="flex-1 border rounded-full py-1.5 text-xs font-medium"
            >
              {l}
            </button>
          ))}
        </div>
        {!produit && (
          <>
            <button
              onClick={() => setScan(true)}
              style={{ background: COLORS.vert }}
              className="w-full text-white rounded-lg py-2.5 mb-2 text-sm font-medium flex items-center justify-center gap-2"
            >
              <ScanLine size={16} /> Scanner le produit
            </button>
            <input
              value={recherche}
              onChange={(e) => setRecherche(e.target.value)}
              placeholder="…ou chercher (nom, code)"
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
            />
            {resultats.map((p) => (
              <button
                key={p.id}
                onClick={() => setProduit(p)}
                style={{ borderColor: "#EBEBEB", color: COLORS.ardoise }}
                className="w-full text-left border rounded-lg px-3 py-2 text-sm mb-1"
              >
                {p.nom}
                <span className="block text-[11px] opacity-50">{p.reference}</span>
              </button>
            ))}
          </>
        )}
        {produit && (
          <>
            <div style={{ color: COLORS.ardoise, background: `${COLORS.vert}12` }} className="rounded-lg px-3 py-2 text-sm font-medium mb-3">
              {produit.nom}
              <button onClick={() => setProduit(null)} className="float-right text-xs underline opacity-60">
                changer
              </button>
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              {mode === "casse" ? "Quantité retirée" : "Quantité en rayon"}
            </div>
            <input
              type="number"
              inputMode="decimal"
              value={qte}
              onChange={(e) => setQte(e.target.value)}
              style={{ borderColor: `${COLORS.vert}33` }}
              className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-3"
            />
            {mode === "stock" && (
              <>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
                  Seuil minimum (facultatif)
                </div>
                <input
                  type="number"
                  inputMode="numeric"
                  value={seuilSaisi}
                  onChange={(e) => setSeuilSaisi(e.target.value)}
                  style={{ borderColor: `${COLORS.vert}33` }}
                  className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-4"
                />
              </>
            )}
            <div className={mode === "casse" ? "flex flex-wrap gap-2 mb-4" : "hidden"}>
              {MOTIFS_CASSE.map((m) => (
                <button
                  key={m}
                  onClick={() => setMotif(m)}
                  style={{
                    background: motif === m ? COLORS.tomate : "transparent",
                    color: motif === m ? "#fff" : COLORS.ardoise,
                    borderColor: `${COLORS.tomate}66`,
                  }}
                  className="border rounded-full px-3 py-1 text-xs font-medium"
                >
                  {m}
                </button>
              ))}
            </div>
            <button onClick={valider} style={{ background: mode === "casse" ? COLORS.tomate : COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium">
              Enregistrer
            </button>
          </>
        )}
        {message && (
          <div style={{ color: COLORS.vert }} className="text-xs mt-3">
            {message}
          </div>
        )}
        {scan && <ScanModal onDetected={detecte} onClose={() => setScan(false)} />}
      </div>
    </div>
  );
}

function CasseManager({ me, casse, saveCasse }) {
  const [periode, setPeriode] = useState(7);
  if (me.role !== "Chef" && me.role !== "Second") return null;
  const liste = casse || [];
  const debut = new Date();
  debut.setDate(debut.getDate() - periode + 1);
  const debutKey = dateKeyLocal(debut);
  const dansPeriode = liste.filter((c) => c.date >= debutKey);
  const total = dansPeriode.reduce((n, c) => n + (Number(c.qte) || 0), 0);
  const parMotif = {};
  const parProduit = {};
  dansPeriode.forEach((c) => {
    parMotif[c.motif] = (parMotif[c.motif] || 0) + (Number(c.qte) || 0);
    parProduit[c.nom] = (parProduit[c.nom] || 0) + (Number(c.qte) || 0);
  });
  const top = Object.entries(parProduit).sort((a, b) => b[1] - a[1]).slice(0, 5);
  const supprimer = async (id) => {
    if (!window.confirm("Supprimer cette ligne ?")) return;
    await saveCasse(liste.filter((c) => c.id !== id));
  };
  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Casse et retraits déclarés par l'équipe (bouton rouge dans l'onglet Produits, ou « Retiré » dans l'onglet DDM).
      </div>
      <div className="flex gap-2 mb-3">
        {[7, 30, 90].map((j) => (
          <button
            key={j}
            onClick={() => setPeriode(j)}
            style={{
              background: periode === j ? COLORS.tomate : "transparent",
              color: periode === j ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.tomate}55`,
            }}
            className="flex-1 border rounded-full py-1.5 text-xs font-medium"
          >
            {j} jours
          </button>
        ))}
      </div>
      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
        <div style={{ color: COLORS.tomate }} className="text-3xl font-bold">
          {total}
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
          pièces retirées sur {periode} jours ({dansPeriode.length} déclaration{dansPeriode.length > 1 ? "s" : ""})
        </div>
        {Object.entries(parMotif).map(([m, n]) => (
          <div key={m} style={{ color: COLORS.ardoise }} className="text-xs flex justify-between py-0.5">
            <span>{m}</span>
            <span className="font-medium">{n}</span>
          </div>
        ))}
        {top.length > 0 && (
          <div className="mt-3">
            <div style={{ color: COLORS.ardoise }} className="text-xs font-medium mb-1">
              Produits les plus concernés
            </div>
            {top.map(([nom, n]) => (
              <div key={nom} style={{ color: COLORS.ardoise }} className="text-xs flex justify-between py-0.5">
                <span className="truncate pr-2">{nom}</span>
                <span className="font-medium">{n}</span>
              </div>
            ))}
          </div>
        )}
      </div>
      {dansPeriode.slice(0, 60).map((c) => (
        <div key={c.id} style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-xl p-3 mb-2 flex items-center gap-2">
          <div className="flex-1 min-w-0">
            <div style={{ color: COLORS.ardoise }} className="text-sm truncate">
              {c.qte} × {c.nom}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-[11px] opacity-60">
              {c.motif} · {c.date.split("-").reverse().join("/")} · {c.by}
            </div>
          </div>
          {me.role === "Chef" && (
            <button onClick={() => supprimer(c.id)} className="opacity-40">
              <Trash2 size={14} color={COLORS.tomate} />
            </button>
          )}
        </div>
      ))}
    </div>
  );
}

// ──────────────────────────────────────────────
// Stock : quantité en rayon, seuil minimum, liste à commander
// ──────────────────────────────────────────────
function produitSousSeuil(p) {
  const seuil = Number(p.seuilMin);
  if (!(seuil > 0)) return false;
  if (p.quantite === undefined || p.quantite === null || p.quantite === "") return false;
  return Number(p.quantite) < seuil;
}

function StockManager({ me, products, saveProducts, manques }) {
  const [recherche, setRecherche] = useState("");
  const [edit, setEdit] = useState(null);
  const [copie, setCopie] = useState("");
  if (me.role !== "Chef" && me.role !== "Second") return null;
  const sous = products.filter(produitSousSeuil);
  const resultats = recherche.trim().length >= 2 ? products.filter((p) => produitCorrespond(p, recherche)).slice(0, 8) : [];
  const sauver = async () => {
    if (!edit) return;
    const seuil = edit.seuilMin === "" ? "" : Number(edit.seuilMin);
    await saveProducts(
      products.map((p) => (p.id === edit.id ? { ...p, seuilMin: seuil, quantite: edit.quantite === "" ? p.quantite : edit.quantite } : p))
    );
    setEdit(null);
    setRecherche("");
  };
  const manquesOuverts = (manques || []).filter((m) => !m.resolved);
  const texte = [
    "À commander — Épicerie La Seyne",
    ...sous.map((p) => `- ${p.nom} (${p.reference || "sans code"}) : ${p.quantite} en rayon, seuil ${p.seuilMin}`),
    manquesOuverts.length ? "Manques signalés :" : "",
    ...manquesOuverts.map((m) => `- ${m.label} (${m.rayon})`),
  ]
    .filter(Boolean)
    .join("\n");
  const partager = async () => {
    try {
      if (navigator.share) await navigator.share({ title: "À commander", text: texte });
      else {
        await navigator.clipboard.writeText(texte);
        setCopie("Liste copiée.");
      }
    } catch (e) {}
  };
  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Fixe un seuil minimum par produit : il passe dans la liste « à commander » quand la quantité en rayon descend en dessous.
      </div>
      {!edit && (
        <>
          <input
            value={recherche}
            onChange={(e) => setRecherche(e.target.value)}
            placeholder="Chercher un produit pour régler son seuil"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
          />
          {resultats.map((p) => (
            <button
              key={p.id}
              onClick={() => setEdit({ id: p.id, nom: p.nom, quantite: p.quantite ?? "", seuilMin: p.seuilMin ?? "" })}
              style={{ borderColor: "#EBEBEB", color: COLORS.ardoise }}
              className="w-full text-left border rounded-lg px-3 py-2 text-sm mb-1"
            >
              {p.nom}
              <span className="block text-[11px] opacity-50">
                Stock : {p.quantite === undefined || p.quantite === "" ? "—" : p.quantite} · Seuil : {p.seuilMin || "—"}
              </span>
            </button>
          ))}
        </>
      )}
      {edit && (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-3">
            {edit.nom}
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Quantité en rayon
          </div>
          <input
            type="number"
            inputMode="numeric"
            value={edit.quantite}
            onChange={(e) => setEdit({ ...edit, quantite: e.target.value })}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-3"
          />
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
            Seuil minimum (vide = pas de seuil)
          </div>
          <input
            type="number"
            inputMode="numeric"
            value={edit.seuilMin}
            onChange={(e) => setEdit({ ...edit, seuilMin: e.target.value })}
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-3"
          />
          <div className="flex gap-2">
            <button onClick={sauver} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium">
              Enregistrer
            </button>
            <button onClick={() => setEdit(null)} style={{ color: COLORS.ardoise }} className="flex-1 border rounded-lg py-2.5 text-sm">
              Annuler
            </button>
          </div>
        </div>
      )}
      <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mt-4 mb-2">
        Sous le seuil ({sous.length}) · manques signalés ({manquesOuverts.length})
      </div>
      {sous.length === 0 && manquesOuverts.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50 mb-3">
          Rien à commander pour l'instant.
        </div>
      )}
      {sous.slice(0, 80).map((p) => (
        <div key={p.id} style={{ background: COLORS.card, border: "1px solid #EBEBEB", borderLeft: `4px solid ${COLORS.tomate}` }} className="rounded-xl p-3 mb-2">
          <div style={{ color: COLORS.ardoise }} className="text-sm truncate">
            {p.nom}
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-[11px] opacity-60">
            {p.quantite} en rayon · seuil {p.seuilMin}
          </div>
        </div>
      ))}
      {(sous.length > 0 || manquesOuverts.length > 0) && (
        <button onClick={partager} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium mt-2">
          Partager la liste à commander
        </button>
      )}
      {copie && (
        <div style={{ color: COLORS.vert }} className="text-xs mt-2">
          {copie}
        </div>
      )}
    </div>
  );
}

// ──────────────────────────────────────────────
// Réception de livraison : bon de livraison Excel + scan des produits reçus
// ──────────────────────────────────────────────
function normaliserCode(c) {
  return String(c || "").trim().replace(/^0+/, "");
}

// ---- Rapprochement libellé du bon → produit de l'app (pour récupérer le code-barres) ----
function jetonsNom(nom) {
  return normaliserTexte(nom)
    .replace(/[^a-z0-9]+/g, " ")
    .split(" ")
    .filter((t) => t.length > 0);
}
function preparerIndexProduits(products) {
  return products
    .filter((p) => p.reference && p.nom)
    .map((p) => {
      const jetons = jetonsNom(p.nom);
      return { p, cle: jetons.join(" "), set: new Set(jetons) };
    });
}
function trouverProduitPourLibelle(libelle, index) {
  const jetons = jetonsNom(libelle);
  if (jetons.length === 0) return null;
  const cle = jetons.join(" ");
  const exact = index.filter((x) => x.cle === cle);
  if (exact.length === 1) return exact[0].p;
  if (exact.length > 1) return null; // plusieurs produits identiques : on ne devine pas
  const set = new Set(jetons);
  let meilleur = null;
  let score1 = 0;
  let score2 = 0;
  index.forEach((x) => {
    let inter = 0;
    set.forEach((t) => {
      if (x.set.has(t)) inter++;
    });
    if (inter === 0) return;
    const sc = inter / (set.size + x.set.size - inter);
    if (sc > score1) {
      score2 = score1;
      score1 = sc;
      meilleur = x.p;
    } else if (sc > score2) score2 = sc;
  });
  // il faut une bonne ressemblance ET un gagnant net
  if (score1 >= 0.6 && score1 - score2 >= 0.1) return meilleur;
  return null;
}
function associerCodes(lignes, products) {
  const index = preparerIndexProduits(products);
  let trouves = 0;
  const next = lignes.map((l) => {
    if (l.code || l.horsBon) return l;
    const p = trouverProduitPourLibelle(l.libelle, index);
    if (!p) return l;
    trouves++;
    return { ...l, code: String(p.reference).trim(), codeAuto: true };
  });
  return { lignes: next, trouves };
}

function parseBonLivraison(rows) {
  const propres = rows.map((r) => (r || []).map((c) => (c == null ? "" : String(c).trim())));
  const estCode = (v) => /^\d{7,14}$/.test(v);
  const aNombre = (v) => v !== "" && !isNaN(Number(String(v).replace(",", ".")));
  let h = -1;
  let iCode = -1, iLib = -1, iQte = -1, iPal = -1;
  for (let i = 0; i < Math.min(propres.length, 20); i++) {
    const en = propres[i].map((c) => c.toLowerCase());
    const generique = /quantit|qt[ée]\b|^qte|colis|nombre|^nb\b|command/;
    const prep = en.findIndex((c) => /pr[ée]par/.test(c) && generique.test(c));
    const q = prep >= 0 ? prep : en.findIndex((c) => /pr[ée]par/.test(c)) >= 0 ? en.findIndex((c) => /pr[ée]par/.test(c)) : en.findIndex((c) => generique.test(c));
    const l = en.findIndex((c) => /libell|d[ée]signation|produit|^nom\b|article/.test(c) && !/code|ean|gtin|barre|r[ée]f/.test(c));
    const k = en.findIndex((c) => /code|ean|gtin|barre|r[ée]f/.test(c));
    if (q >= 0 && (l >= 0 || k >= 0)) {
      h = i;
      iQte = q;
      iLib = l;
      iCode = k;
      iPal = en.findIndex((c) => /palette|^pal\b|^pal\.|n°\s*pal|num[ée]ro.*pal/.test(c));
      break;
    }
  }
  const lignes = [];
  const ajouter = (code, libelle, attendu, palette = "", rupture = false) => {
    code = String(code || "").trim();
    libelle = String(libelle || "").trim();
    if (!code && !libelle) return;
    const cle = normaliserCode(code) || libelle.toLowerCase();
    palette = String(palette || "").trim();
    const ex = lignes.find((x) => (normaliserCode(x.code) || x.libelle.toLowerCase()) === cle && (x.palette || "") === palette);
    if (ex) {
      ex.attendu += attendu;
      ex.rupture = !!ex.rupture && rupture && ex.attendu === 0;
    } else lignes.push({ id: uid(), code, libelle: libelle || code, attendu, recu: 0, palette, rupture });
  };
  if (h >= 0) {
    propres.slice(h + 1).forEach((r) => {
      const qte = Number(String(r[iQte] || "").replace(",", "."));
      const brut = String(r[iQte] || "").trim();
      ajouter(iCode >= 0 ? r[iCode] : "", iLib >= 0 ? r[iLib] : "", isNaN(qte) ? 0 : qte, iPal >= 0 ? r[iPal] : "", brut !== "" && qte === 0);
    });
  } else {
    // pas d'en-tête reconnu : code = nombre long, libellé = texte, quantité = dernier petit nombre
    propres.forEach((r) => {
      const code = r.find((c) => estCode(c)) || "";
      const libelle = r.find((c) => c && /[a-zà-ÿ]/i.test(c) && !estCode(c)) || "";
      const nombres = r.filter((c) => aNombre(c) && !estCode(c));
      const qte = nombres.length ? Number(String(nombres[nombres.length - 1]).replace(",", ".")) : 0;
      if (libelle || code) ajouter(code, libelle, qte);
    });
  }
  return lignes.filter((l) => l.libelle);
}

function LivraisonReception({ me, products, livraisons, saveLivraisons, manques, saveManques, onClose }) {
  const [courante, setCourante] = useState(null); // id de la livraison ouverte
  const [scan, setScan] = useState(false);
  const [qtePopup, setQtePopup] = useState(null); // { ligneId, qte }
  const [recherche, setRecherche] = useState("");
  const [filtre, setFiltre] = useState("tous");
  const [message, setMessage] = useState("");
  const [confirmeFin, setConfirmeFin] = useState(false);
  const [signalerManques, setSignalerManques] = useState(true);
  const [paletteSel, setPaletteSel] = useState(null);
  const [assoc, setAssoc] = useState(null); // { ligneId, recherche, depuisScan }
  const liste = livraisons || [];
  const liv = liste.find((l) => l.id === courante) || null;
  const lectureSeule = liv && liv.statut === "terminée";
  useEffect(() => {
    setPaletteSel(null);
  }, [courante]);
  const palettes = liv
    ? [...new Set(liv.lignes.map((l) => String(l.palette || "").trim()).filter(Boolean))].sort((a, b) =>
        a.localeCompare(b, "fr", { numeric: true })
      )
    : [];
  const palComplete = (p) => {
    const ls = liv.lignes.filter((l) => String(l.palette || "") === p && !l.horsBon);
    return ls.length > 0 && ls.every((l) => (Number(l.recu) || 0) >= (Number(l.attendu) || 0));
  };
  // palette affichée : celle choisie, sinon la première pas encore complète
  const palActive = !liv || palettes.length === 0 ? "__tous__" : paletteSel || palettes.find((p) => !palComplete(p)) || palettes[0];

  const majLiv = async (nouvelle) => {
    await saveLivraisons(liste.map((l) => (l.id === nouvelle.id ? nouvelle : l)));
  };
  const creer = async (lignes, titre) => {
    const nouvelle = {
      id: uid(),
      titre,
      date: todayKey(),
      statut: "en cours",
      createdBy: me.name,
      createdAt: new Date().toISOString(),
      lignes,
    };
    await saveLivraisons([nouvelle, ...liste].slice(0, 20));
    setCourante(nouvelle.id);
  };
  const importerExcel = async (e) => {
    const f = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!f) return;
    try {
      const wb = XLSX.read(await f.arrayBuffer(), { type: "array" });
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: "", raw: false });
      const lignes = parseBonLivraison(rows);
      if (lignes.length === 0) {
        setMessage("Aucune ligne exploitable dans ce fichier (il faut au moins un libellé ou un code, et une quantité).");
        return;
      }
      const r = associerCodes(lignes, products);
      await creer(r.lignes, f.name.replace(/\.[^.]+$/, ""));
      const sansCode = r.lignes.filter((l) => !l.code).length;
      setMessage(
        `${r.trouves} code${r.trouves > 1 ? "s" : ""}-barres retrouvé${r.trouves > 1 ? "s" : ""} dans tes produits` +
          (sansCode ? `, ${sansCode} article${sansCode > 1 ? "s" : ""} à associer à la main.` : ".")
      );
    } catch (err) {
      setMessage("Fichier illisible. Utilise un .xlsx, .xls ou .csv.");
    }
  };

  const trouverLigne = (code) => {
    if (!liv) return null;
    const n = normaliserCode(code);
    const produit = products.find((p) => p.reference && normaliserCode(p.reference) === n);
    const nom = produit ? (produit.nom || "").trim().toLowerCase() : null;
    const correspond = (l) =>
      (l.code && normaliserCode(l.code) === n) || (nom && l.libelle.trim().toLowerCase() === nom);
    // d'abord sur la palette en cours, ensuite sur les autres
    const surPalette = liv.lignes.find((l) => correspond(l) && (palActive === "__tous__" || String(l.palette || "") === palActive));
    if (surPalette) return surPalette;
    return liv.lignes.find((l) => correspond(l)) || null;
  };
  const detecte = (code) => {
    setScan(false);
    if (!liv || lectureSeule) return;
    let ligne = trouverLigne(code);
    if (!ligne) {
      const produit = products.find((p) => p.reference && normaliserCode(p.reference) === normaliserCode(code));
      ligne = {
        id: uid(),
        code: String(code).trim(),
        libelle: produit ? produit.nom : "Produit inconnu " + code,
        attendu: 0,
        recu: 0,
        horsBon: true,
        palette: palActive === "__tous__" ? "" : palActive,
      };
      majLiv({ ...liv, lignes: [...liv.lignes, ligne] });
    }
    setQtePopup({ ligneId: ligne.id, qte: "1", ligne });
  };
  const ajouterQte = async (suivant) => {
    if (!qtePopup || !liv) return;
    const n = Number(String(qtePopup.qte).replace(",", "."));
    if (!(n > 0)) return;
    const lignes = liv.lignes.map((l) => (l.id === qtePopup.ligneId ? { ...l, recu: (Number(l.recu) || 0) + n } : l));
    // la ligne « hors bon » vient d'être ajoutée : on la prend dans qtePopup si elle n'est pas encore dans liv
    const dejaLa = lignes.some((l) => l.id === qtePopup.ligneId);
    const finales = dejaLa ? lignes : [...lignes, { ...qtePopup.ligne, recu: n }];
    await majLiv({ ...liv, lignes: finales });
    setQtePopup(null);
    if (suivant) setScan(true);
  };
  const changer = async (ligneId, delta) => {
    if (!liv || lectureSeule) return;
    await majLiv({
      ...liv,
      lignes: liv.lignes.map((l) => (l.id === ligneId ? { ...l, recu: Math.max(0, (Number(l.recu) || 0) + delta) } : l)),
    });
  };
  const fixer = async (ligneId, valeur) => {
    if (!liv || lectureSeule) return;
    const n = valeur === "" ? 0 : Math.max(0, Number(String(valeur).replace(",", ".")) || 0);
    await majLiv({ ...liv, lignes: liv.lignes.map((l) => (l.id === ligneId ? { ...l, recu: n } : l)) });
  };

  const etat = (l) => {
    const r = Number(l.recu) || 0;
    const a = Number(l.attendu) || 0;
    if (l.horsBon) return "hors";
    if (l.rupture) return "rupture";
    if (r === 0) return "attente";
    if (r < a) return "partiel";
    if (r === a) return "ok";
    return "exces";
  };
  const couleurs = { attente: "#9A9186", partiel: COLORS.moutarde, ok: COLORS.vertClair, exces: COLORS.tomate, hors: COLORS.tomate, rupture: COLORS.tomate };

  const bilan = (lv) => {
    const ruptures = lv.lignes.filter((l) => l.rupture);
    const manquants = lv.lignes.filter((l) => !l.horsBon && !l.rupture && (Number(l.recu) || 0) < (Number(l.attendu) || 0));
    const exces = lv.lignes.filter((l) => !l.horsBon && !l.rupture && (Number(l.recu) || 0) > (Number(l.attendu) || 0));
    const hors = lv.lignes.filter((l) => l.horsBon && (Number(l.recu) || 0) > 0);
    const totalAttendu = lv.lignes.reduce((n, l) => n + (l.horsBon ? 0 : Number(l.attendu) || 0), 0);
    const totalRecu = lv.lignes.reduce((n, l) => n + (Number(l.recu) || 0), 0);
    return { manquants, exces, hors, ruptures, totalAttendu, totalRecu };
  };
  const texteBilan = (lv) => {
    const b = bilan(lv);
    const fr = lv.date.split("-").reverse().join("/");
    return [
      `Réception du ${fr} — ${lv.titre}`,
      `Reçu : ${b.totalRecu} / attendu : ${b.totalAttendu}`,
      b.ruptures.length ? `RUPTURES (${b.ruptures.length}) :\n` + b.ruptures.map((l) => `- ${l.palette ? "[P" + l.palette + "] " : ""}${l.libelle}`).join("\n") : "",
      b.manquants.length ? `Manquants (${b.manquants.length}) :\n` + b.manquants.map((l) => `- ${l.palette ? "[P" + l.palette + "] " : ""}${l.libelle} : ${l.recu || 0}/${l.attendu}`).join("\n") : "Aucun manquant.",
      b.exces.length ? `En trop (${b.exces.length}) :\n` + b.exces.map((l) => `- ${l.libelle} : ${l.recu}/${l.attendu}`).join("\n") : "",
      b.hors.length ? `Hors bon (${b.hors.length}) :\n` + b.hors.map((l) => `- ${l.libelle} : ${l.recu}`).join("\n") : "",
    ]
      .filter(Boolean)
      .join("\n");
  };
  const partager = async () => {
    if (!liv) return;
    const t = texteBilan(liv);
    try {
      if (navigator.share) await navigator.share({ title: "Réception " + liv.titre, text: t });
      else {
        await navigator.clipboard.writeText(t);
        setMessage("Bilan copié.");
      }
    } catch (e) {}
  };
  const terminer = async () => {
    if (!liv) return;
    const b = bilan(liv);
    await majLiv({ ...liv, statut: "terminée", closedAt: new Date().toISOString(), closedBy: me.name });
    if (signalerManques && b.manquants.length > 0) {
      const nouveaux = b.manquants.map((l) => {
        const p = products.find((x) => x.reference && l.code && normaliserCode(x.reference) === normaliserCode(l.code));
        return {
          id: uid(),
          label: `Livraison${l.palette ? " palette " + l.palette : ""} : ${l.libelle}`,
          rayon: (p && getProductRayons(p)[0]) || "Général",
          quantite: (Number(l.attendu) || 0) - (Number(l.recu) || 0),
          unite: "",
          reportedBy: me.name,
          createdAt: new Date().toISOString(),
          resolved: false,
        };
      });
      await saveManques([...nouveaux, ...(manques || [])]);
    }
    setConfirmeFin(false);
  };
  const chercherCodes = async () => {
    if (!liv) return;
    const r = associerCodes(liv.lignes, products);
    await majLiv({ ...liv, lignes: r.lignes });
    const restants = r.lignes.filter((l) => !l.code && !l.horsBon).length;
    setMessage(
      r.trouves
        ? `${r.trouves} code${r.trouves > 1 ? "s" : ""}-barres retrouvé${r.trouves > 1 ? "s" : ""}` + (restants ? `, ${restants} restant${restants > 1 ? "s" : ""}.` : ".")
        : "Aucun nouveau code trouvé automatiquement."
    );
  };
  const associerProduit = async (produit) => {
    if (!assoc || !liv) return;
    const code = String(produit.reference || "").trim();
    await majLiv({
      ...liv,
      lignes: liv.lignes.map((l) => (l.id === assoc.ligneId ? { ...l, code, codeAuto: true } : l)),
    });
    setAssoc(null);
  };
  // un code scanné inconnu : c'est en fait une ligne du bon qui n'avait pas de code
  const associerScanALigne = async (ligneBon) => {
    if (!qtePopup || !liv) return;
    const horsId = qtePopup.ligneId;
    const code = qtePopup.ligne.code;
    const lignes = liv.lignes.filter((l) => l.id !== horsId).map((l) => (l.id === ligneBon.id ? { ...l, code, codeAuto: true } : l));
    await majLiv({ ...liv, lignes });
    setQtePopup({ ligneId: ligneBon.id, qte: qtePopup.qte, ligne: { ...ligneBon, code } });
    setAssoc(null);
  };
  const supprimer = async (id) => {
    if (!window.confirm("Supprimer cette livraison ?")) return;
    await saveLivraisons(liste.filter((l) => l.id !== id));
    if (courante === id) setCourante(null);
  };

  const entete = (titre, retour) => (
    <div style={{ background: COLORS.moutarde }} className="px-4 pt-4 pb-3 flex items-center justify-between">
      <div className="text-white flex items-center gap-2 min-w-0">
        {retour && (
          <button onClick={retour} aria-label="Retour">
            <ChevronLeft size={22} />
          </button>
        )}
        <div style={{ fontFamily: "'Poppins', sans-serif" }} className="text-lg font-bold truncate">
          {titre}
        </div>
      </div>
      <button onClick={onClose} className="text-white" aria-label="Fermer">
        <X size={22} />
      </button>
    </div>
  );

  // ---------- écran 1 : liste des livraisons ----------
  if (!liv) {
    const enCours = liste.filter((l) => l.statut !== "terminée");
    const finies = liste.filter((l) => l.statut === "terminée");
    return (
      <div className="fixed inset-0 z-[55] flex flex-col" style={{ background: COLORS.creme }}>
        {entete("Réception de livraison", null)}
        <div className="flex-1 overflow-y-auto p-4">
          <label
            style={{ background: COLORS.moutarde }}
            className="block w-full text-white rounded-lg py-3 text-sm font-medium text-center mb-2"
          >
            <FileSpreadsheet size={16} className="inline mr-2 -mt-0.5" />
            Importer le bon de livraison (Excel)
            <input type="file" accept=".xlsx,.xls,.csv" onChange={importerExcel} className="hidden" />
          </label>
          <button
            onClick={() => creer([], "Livraison du " + new Date().toLocaleDateString("fr-FR"))}
            style={{ borderColor: `${COLORS.moutarde}`, color: COLORS.ardoise }}
            className="w-full border-2 rounded-lg py-2.5 text-sm font-medium mb-2"
          >
            Livraison sans bon (scan libre)
          </button>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
            Le fichier doit avoir une colonne quantité (la colonne « préparée » est prise en priorité ; un article à 0 passe en RUPTURE), et un libellé et/ou un code article. Une colonne « Palette » (numéro de palette) permet de réceptionner une palette à la fois. L'en-tête est reconnu tout seul.
          </div>
          {message && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-3">
              {message}
            </div>
          )}
          {enCours.length > 0 && (
            <>
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
                En cours
              </div>
              {enCours.map((l) => {
                const b = bilan(l);
                return (
                  <button
                    key={l.id}
                    onClick={() => setCourante(l.id)}
                    style={{ background: COLORS.card, border: "1px solid #EBEBEB", borderLeft: `4px solid ${COLORS.moutarde}` }}
                    className="w-full text-left rounded-xl p-3 mb-2"
                  >
                    <div style={{ color: COLORS.ardoise }} className="text-sm font-medium truncate">
                      {l.titre}
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                      {l.date.split("-").reverse().join("/")} · {b.totalRecu}/{b.totalAttendu} reçus · par {l.createdBy}
                    </div>
                  </button>
                );
              })}
            </>
          )}
          {finies.length > 0 && (
            <>
              <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2 mt-4">
                Terminées
              </div>
              {finies.map((l) => {
                const b = bilan(l);
                return (
                  <div key={l.id} style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-xl p-3 mb-2 flex items-center gap-2">
                    <button onClick={() => setCourante(l.id)} className="flex-1 min-w-0 text-left">
                      <div style={{ color: COLORS.ardoise }} className="text-sm font-medium truncate">
                        {l.titre}
                      </div>
                      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                        {l.date.split("-").reverse().join("/")} · {b.totalRecu}/{b.totalAttendu} · {b.manquants.length} manquant{b.manquants.length > 1 ? "s" : ""}
                      </div>
                    </button>
                    {(me.role === "Chef" || me.role === "Second") && (
                      <button onClick={() => supprimer(l.id)} className="opacity-40">
                        <Trash2 size={14} color={COLORS.tomate} />
                      </button>
                    )}
                  </div>
                );
              })}
            </>
          )}
        </div>
      </div>
    );
  }

  // ---------- écran 2 : réception ----------
  const b = bilan(liv);
  const visibles = liv.lignes
    .filter((l) => palActive === "__tous__" || String(l.palette || "") === palActive)
    .filter((l) => (recherche.trim() ? (produitCorrespond({ nom: l.libelle, reference: l.code }, recherche)) : true))
    .filter((l) => {
      if (filtre === "rupture") return !!l.rupture;
      if (filtre === "reste") return !l.horsBon && !l.rupture && (Number(l.recu) || 0) < (Number(l.attendu) || 0);
      if (filtre === "ecarts") return ["partiel", "exces", "hors"].includes(etat(l));
      return true;
    });
  const nbComplets = liv.lignes.filter((l) => !l.horsBon && !l.rupture && (Number(l.recu) || 0) >= (Number(l.attendu) || 0)).length;
  const nbBon = liv.lignes.filter((l) => !l.horsBon && !l.rupture).length;
  return (
    <div className="fixed inset-0 z-[55] flex flex-col" style={{ background: COLORS.creme }}>
      {entete(liv.titre, () => setCourante(null))}
      <div className="flex-1 overflow-y-auto p-4 pb-32">
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-3 mb-3">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
            {b.totalRecu} / {b.totalAttendu} unités reçues
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
            {nbComplets}/{nbBon} références complètes
            {b.ruptures.length ? ` · ${b.ruptures.length} rupture${b.ruptures.length > 1 ? "s" : ""}` : ""}
            {b.hors.length ? ` · ${b.hors.length} hors bon` : ""}
            {lectureSeule ? " · réception terminée" : ""}
          </div>
          <div style={{ background: "#EBEBEB" }} className="h-2 rounded-full mt-2 overflow-hidden">
            <div
              style={{ background: COLORS.vertClair, width: `${b.totalAttendu ? Math.min(100, Math.round((b.totalRecu / b.totalAttendu) * 100)) : 0}%` }}
              className="h-full"
            />
          </div>
        </div>
        {palettes.length > 0 && (
          <div className="mb-3">
            <div style={{ color: COLORS.ardoise }} className="text-[11px] uppercase tracking-wide opacity-50 mb-1">
              Palette en cours
            </div>
            <div className="flex gap-2 overflow-x-auto pb-1">
              {[...palettes, "__tous__"].map((p) => {
                const ls = p === "__tous__" ? liv.lignes : liv.lignes.filter((l) => String(l.palette || "") === p);
                const recuP = ls.reduce((n, l) => n + (Number(l.recu) || 0), 0);
                const attP = ls.reduce((n, l) => n + (l.horsBon ? 0 : Number(l.attendu) || 0), 0);
                const fini = p !== "__tous__" && palComplete(p);
                const actif = palActive === p;
                return (
                  <button
                    key={p}
                    onClick={() => setPaletteSel(p)}
                    style={{
                      background: actif ? COLORS.moutarde : fini ? `${COLORS.vertClair}22` : "#fff",
                      color: actif ? "#fff" : COLORS.ardoise,
                      borderColor: actif ? COLORS.moutarde : fini ? COLORS.vertClair : "#DDD",
                    }}
                    className="shrink-0 border-2 rounded-xl px-3 py-1.5 text-left"
                  >
                    <div className="text-xs font-bold">{p === "__tous__" ? "Toutes" : `Palette ${p}`}{fini ? " ✓" : ""}</div>
                    <div className="text-[10px] opacity-80">
                      {recuP}/{attP}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        )}
        <input
          value={recherche}
          onChange={(e) => setRecherche(e.target.value)}
          placeholder="Chercher dans le bon (nom, code)"
          style={{ borderColor: `${COLORS.moutarde}66` }}
          className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2 bg-white"
        />
        <div className="flex gap-2 mb-3">
          {[
            ["tous", "Tout"],
            ["reste", "À recevoir"],
            ["ecarts", "Écarts"],
            ...(b.ruptures.length ? [["rupture", `Ruptures (${b.ruptures.length})`]] : []),
          ].map(([k, lab]) => (
            <button
              key={k}
              onClick={() => setFiltre(k)}
              style={{
                background: filtre === k ? COLORS.moutarde : "transparent",
                color: filtre === k ? "#fff" : COLORS.ardoise,
                borderColor: `${COLORS.moutarde}88`,
              }}
              className="flex-1 border rounded-full py-1.5 text-xs font-medium"
            >
              {lab}
            </button>
          ))}
        </div>
        {message && (
          <div style={{ color: COLORS.vert }} className="text-xs mb-2">
            {message}
          </div>
        )}
        {!lectureSeule && liv.lignes.some((l) => !l.code && !l.horsBon) && (
          <button
            onClick={chercherCodes}
            style={{ borderColor: COLORS.moutarde, color: COLORS.ardoise }}
            className="w-full border-2 rounded-lg py-2 text-xs font-medium mb-3"
          >
            Retrouver les codes-barres manquants ({liv.lignes.filter((l) => !l.code && !l.horsBon).length})
          </button>
        )}
        {liv.lignes.length === 0 && (
          <div style={{ color: COLORS.ardoise }} className="text-sm opacity-60 text-center py-8">
            Livraison sans bon : scanne les produits reçus, ils s'ajoutent à la liste.
          </div>
        )}
        {visibles.slice(0, 150).map((l) => {
          const e = etat(l);
          return (
            <div
              key={l.id}
              style={{
                background: l.rupture ? `${COLORS.tomate}12` : COLORS.card,
                border: l.rupture ? `1px solid ${COLORS.tomate}66` : "1px solid #EBEBEB",
                borderLeft: `4px solid ${couleurs[e]}`,
              }}
              className="rounded-xl p-3 mb-2"
            >
              <div
                style={{ color: l.rupture ? COLORS.tomate : COLORS.ardoise, fontWeight: l.rupture ? 800 : 500 }}
                className="text-sm"
              >
                {l.rupture && (
                  <span style={{ background: COLORS.tomate, color: "#fff" }} className="text-[10px] font-extrabold px-1.5 py-0.5 rounded mr-2 tracking-wide">
                    RUPTURE
                  </span>
                )}
                {l.libelle}
                {l.horsBon && (
                  <span style={{ color: COLORS.tomate }} className="text-[10px] ml-2 font-semibold">
                    HORS BON
                  </span>
                )}
              </div>
              <div className="flex items-center gap-2 mt-2">
                <div style={{ color: COLORS.ardoise }} className="text-[11px] opacity-50 flex-1 truncate">
                  {palActive === "__tous__" && l.palette ? `P${l.palette} · ` : ""}
                  {l.code ? l.code : (
                    <span style={{ color: COLORS.tomate }}>sans code-barres</span>
                  )}
                </div>
                {!l.code && !l.horsBon && !lectureSeule && (
                  <button
                    onClick={() => setAssoc({ ligneId: l.id, recherche: l.libelle.split(" ").slice(0, 2).join(" ") })}
                    style={{ color: COLORS.moutarde }}
                    className="text-[11px] font-semibold underline"
                  >
                    Associer
                  </button>
                )}
                {!lectureSeule && (
                  <button onClick={() => changer(l.id, -1)} className="w-8 h-8 rounded-lg border flex items-center justify-center" style={{ borderColor: "#DDD" }}>
                    <Minus size={14} color={COLORS.ardoise} />
                  </button>
                )}
                <input
                  type="number"
                  inputMode="decimal"
                  value={l.recu === 0 ? "" : l.recu}
                  placeholder="0"
                  disabled={lectureSeule}
                  onChange={(ev) => fixer(l.id, ev.target.value)}
                  style={{ color: couleurs[e], borderColor: "#DDD" }}
                  className="w-14 text-center border rounded-lg py-1 text-sm font-bold outline-none"
                />
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 w-12">
                  / {l.horsBon ? "—" : l.attendu}
                </div>
                {!lectureSeule && (
                  <button onClick={() => changer(l.id, 1)} className="w-8 h-8 rounded-lg border flex items-center justify-center" style={{ borderColor: "#DDD" }}>
                    <Plus size={14} color={COLORS.ardoise} />
                  </button>
                )}
              </div>
            </div>
          );
        })}
        {visibles.length > 150 && (
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 text-center">
            150 premières lignes sur {visibles.length} : utilise la recherche.
          </div>
        )}
      </div>

      <div style={{ background: "#fff", borderTop: "1px solid #EBEBEB" }} className="absolute bottom-0 left-0 right-0 p-3 flex gap-2">
        {!lectureSeule ? (
          <>
            <button
              onClick={() => setScan(true)}
              style={{ background: COLORS.moutarde }}
              className="flex-1 text-white rounded-lg py-3 text-sm font-medium flex items-center justify-center gap-2"
            >
              <ScanLine size={16} /> Scanner
            </button>
            <button
              onClick={() => setConfirmeFin(true)}
              style={{ background: COLORS.vert }}
              className="flex-1 text-white rounded-lg py-3 text-sm font-medium"
            >
              Terminer
            </button>
          </>
        ) : (
          <button onClick={partager} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-3 text-sm font-medium">
            Partager le bilan
          </button>
        )}
      </div>

      {scan && <ScanModal onDetected={detecte} onClose={() => setScan(false)} />}

      {qtePopup && (
        <div className="fixed inset-0 flex items-center justify-center p-5" style={{ background: "rgba(38,36,33,0.6)", zIndex: 70 }}>
          <div style={{ background: COLORS.card }} className="w-full max-w-sm rounded-2xl p-5">
            <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-base font-bold mb-1">
              {qtePopup.ligne.libelle}
            </div>
            {(() => {
              const ligne = liv.lignes.find((x) => x.id === qtePopup.ligneId) || qtePopup.ligne;
              return (
                <div style={{ color: ligne.horsBon || ligne.rupture ? COLORS.tomate : COLORS.ardoise, fontWeight: ligne.rupture ? 700 : 400 }} className="text-xs opacity-90 mb-3">
                  {ligne.rupture
                    ? "⚠ RUPTURE annoncée sur le bon (quantité préparée : 0)."
                    : ligne.horsBon
                    ? "Ce produit n'est pas dans le bon de livraison."
                    : `Déjà reçu : ${Number(ligne.recu) || 0} / attendu : ${ligne.attendu}` +
                      (palActive !== "__tous__" && ligne.palette && String(ligne.palette) !== palActive
                        ? ` — ⚠ prévu sur la palette ${ligne.palette}, pas sur la ${palActive}`
                        : "")}
                </div>
              );
            })()}
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-1">
              Quantité reçue
            </div>
            <div className="flex items-center gap-2 mb-4">
              <button
                onClick={() => setQtePopup({ ...qtePopup, qte: String(Math.max(1, (Number(qtePopup.qte) || 1) - 1)) })}
                className="w-11 h-11 rounded-lg border flex items-center justify-center"
                style={{ borderColor: "#DDD" }}
              >
                <Minus size={18} color={COLORS.ardoise} />
              </button>
              <input
                type="number"
                inputMode="decimal"
                value={qtePopup.qte}
                onChange={(ev) => setQtePopup({ ...qtePopup, qte: ev.target.value })}
                className="flex-1 text-center border rounded-lg py-2 text-xl font-bold outline-none"
                style={{ borderColor: "#DDD", color: COLORS.ardoise }}
              />
              <button
                onClick={() => setQtePopup({ ...qtePopup, qte: String((Number(qtePopup.qte) || 0) + 1) })}
                className="w-11 h-11 rounded-lg border flex items-center justify-center"
                style={{ borderColor: "#DDD" }}
              >
                <Plus size={18} color={COLORS.ardoise} />
              </button>
            </div>
            {qtePopup.ligne.horsBon && liv.lignes.some((l) => !l.code && !l.horsBon) && (
              <button
                onClick={() => setAssoc({ depuisScan: true, recherche: "" })}
                style={{ borderColor: COLORS.moutarde, color: COLORS.ardoise }}
                className="w-full border-2 rounded-lg py-2 text-xs font-medium mb-3"
              >
                C'est un article du bon (sans code) : l'associer
              </button>
            )}
            <button onClick={() => ajouterQte(true)} style={{ background: COLORS.moutarde }} className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-2">
              Ajouter et scanner le suivant
            </button>
            <div className="flex gap-2">
              <button onClick={() => ajouterQte(false)} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium">
                Ajouter
              </button>
              <button onClick={() => setQtePopup(null)} style={{ color: COLORS.ardoise, border: "1px solid #DDD" }} className="flex-1 rounded-lg py-2.5 text-sm">
                Annuler
              </button>
            </div>
          </div>
        </div>
      )}

      {assoc && (
        <div className="fixed inset-0 flex items-center justify-center p-5" style={{ background: "rgba(38,36,33,0.6)", zIndex: 80 }}>
          <div style={{ background: COLORS.card }} className="w-full max-w-sm rounded-2xl p-5 max-h-[85vh] overflow-y-auto">
            <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-base font-bold mb-1">
              {assoc.depuisScan ? "Quel article du bon ?" : "Quel produit de l'app ?"}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
              {assoc.depuisScan
                ? "Choisis la ligne du bon qui correspond au code scanné."
                : "Choisis le produit : son code-barres sera repris sur cette ligne du bon."}
            </div>
            <input
              autoFocus
              value={assoc.recherche}
              onChange={(ev) => setAssoc({ ...assoc, recherche: ev.target.value })}
              placeholder="Chercher (nom, code)"
              style={{ borderColor: `${COLORS.moutarde}66` }}
              className="w-full border rounded-lg px-3 py-2 text-sm outline-none mb-2"
            />
            {(assoc.depuisScan
              ? liv.lignes.filter((l) => !l.code && !l.horsBon && produitCorrespond({ nom: l.libelle, reference: "" }, assoc.recherche))
              : products.filter((p) => p.reference && assoc.recherche.trim().length >= 2 && produitCorrespond(p, assoc.recherche))
            )
              .slice(0, 12)
              .map((x) => (
                <button
                  key={x.id}
                  onClick={() => (assoc.depuisScan ? associerScanALigne(x) : associerProduit(x))}
                  style={{ borderColor: "#EBEBEB", color: COLORS.ardoise }}
                  className="w-full text-left border rounded-lg px-3 py-2 text-sm mb-1"
                >
                  {assoc.depuisScan ? x.libelle : x.nom}
                  {!assoc.depuisScan && <span className="block text-[11px] opacity-50">{x.reference}</span>}
                </button>
              ))}
            <button onClick={() => setAssoc(null)} style={{ color: COLORS.ardoise, border: "1px solid #DDD" }} className="w-full rounded-lg py-2.5 text-sm mt-2">
              Annuler
            </button>
          </div>
        </div>
      )}

      {confirmeFin && (
        <div className="fixed inset-0 flex items-center justify-center p-5" style={{ background: "rgba(38,36,33,0.6)", zIndex: 70 }}>
          <div style={{ background: COLORS.card }} className="w-full max-w-sm rounded-2xl p-5 max-h-[85vh] overflow-y-auto">
            <div style={{ color: COLORS.ardoise, fontFamily: "'Poppins', sans-serif" }} className="text-base font-bold mb-2">
              Terminer la réception ?
            </div>
            <pre style={{ color: COLORS.ardoise, whiteSpace: "pre-wrap", fontFamily: "inherit" }} className="text-xs opacity-80 mb-3">
              {texteBilan(liv)}
            </pre>
            {b.manquants.length > 0 && (
              <label style={{ color: COLORS.ardoise }} className="flex items-center gap-2 text-xs mb-3">
                <input type="checkbox" checked={signalerManques} onChange={(ev) => setSignalerManques(ev.target.checked)} />
                Signaler les {b.manquants.length} manquants au Chef (rapports)
              </label>
            )}
            <div className="flex gap-2">
              <button onClick={terminer} style={{ background: COLORS.vert }} className="flex-1 text-white rounded-lg py-2.5 text-sm font-medium">
                Terminer
              </button>
              <button onClick={() => setConfirmeFin(false)} style={{ color: COLORS.ardoise, border: "1px solid #DDD" }} className="flex-1 rounded-lg py-2.5 text-sm">
                Continuer
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function SauvegardesAuto({ me }) {
  const [liste, setListe] = useState(null);
  const [msg, setMsg] = useState("");
  const [busy, setBusy] = useState(false);
  const charger = useCallback(async () => {
    try {
      const { data } = await supabase.from("app_data").select("key,value").like("key", "backup_%");
      const l = (data || [])
        .map((r) => ({ cle: r.key, ...(r.value || {}), data: undefined }))
        .sort((a, b) => (a.cle < b.cle ? 1 : -1));
      setListe(l);
    } catch (e) {
      setListe([]);
    }
  }, []);
  useEffect(() => {
    charger();
  }, [charger]);
  const maintenant = async () => {
    setBusy(true);
    setMsg("");
    const d = new Date();
    const cle = "backup_" + todayKey() + "_" + String(d.getHours()).padStart(2, "0") + String(d.getMinutes()).padStart(2, "0");
    const r = await creerSnapshot(me.name, cle);
    setMsg(r.ok ? "Sauvegarde créée." : "Échec : " + r.raison);
    setBusy(false);
    charger();
  };
  const restaurer = async (cle) => {
    if (me.role !== "Chef") return;
    if (!window.confirm("Restaurer cette sauvegarde ? Les données actuelles seront REMPLACÉES par celles de cette date (une copie de l'état actuel est faite avant).")) return;
    if (!window.confirm("Dernière confirmation : restaurer maintenant ?")) return;
    setBusy(true);
    setMsg("");
    try {
      const avant = await creerSnapshot(me.name, "backup_" + todayKey() + "_avant-restauration");
      if (!avant.ok) {
        setMsg("Restauration annulée : impossible de copier l'état actuel d'abord (" + avant.raison + ").");
        setBusy(false);
        return;
      }
      const { data: ligne } = await supabase.from("app_data").select("value").eq("key", cle).maybeSingle();
      const donnees = ligne && ligne.value && ligne.value.data;
      if (!donnees) throw new Error("sauvegarde illisible");
      for (const k of Object.keys(donnees)) {
        const { error } = await supabase.from("app_data").upsert({ key: k, value: donnees[k] }, { onConflict: "key" });
        if (error) throw new Error(error.message);
      }
      setMsg("Restauration terminée, rechargement…");
      setTimeout(() => window.location.reload(), 1200);
    } catch (e) {
      setMsg("Erreur pendant la restauration : " + ((e && e.message) || "inconnue"));
      setBusy(false);
    }
  };
  const fr = (iso) => (iso ? new Date(iso).toLocaleString("fr-FR", { dateStyle: "short", timeStyle: "short" }) : "—");
  return (
    <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
      <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
        Sauvegardes automatiques
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Une copie complète de l'app est faite chaque jour, à la première ouverture d'un Chef ou d'un Second. Les 14 dernières sont gardées.
      </div>
      <button
        onClick={maintenant}
        disabled={busy}
        style={{ background: COLORS.vert, opacity: busy ? 0.6 : 1 }}
        className="w-full text-white rounded-lg py-2.5 text-sm font-medium mb-2"
      >
        Sauvegarder maintenant
      </button>
      {msg && (
        <div style={{ color: COLORS.vert }} className="text-xs mb-2">
          {msg}
        </div>
      )}
      {liste === null && (
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
          Chargement…
        </div>
      )}
      {liste && liste.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
          Aucune sauvegarde pour l'instant.
        </div>
      )}
      {(liste || []).map((b) => (
        <div key={b.cle} style={{ borderTop: "1px solid #EBEBEB" }} className="py-2 flex items-center gap-2">
          <div className="flex-1 min-w-0">
            <div style={{ color: COLORS.ardoise }} className="text-xs font-medium">
              {fr(b.createdAt)}
              {String(b.cle).includes("avant-restauration") ? " · avant restauration" : ""}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-[11px] opacity-60">
              {b.nbProduits ?? "?"} produits · {b.nbComptes ?? "?"} comptes · par {b.by || "?"}
            </div>
          </div>
          {me.role === "Chef" && (
            <button onClick={() => restaurer(b.cle)} disabled={busy} style={{ color: COLORS.tomate }} className="text-[11px] underline shrink-0">
              Restaurer
            </button>
          )}
        </div>
      ))}
    </div>
  );
}

function SauvegardeManager({ products, tasks, inventaires, saveProducts, me }) {
  const [fait, setFait] = useState("");
  const [importMsg, setImportMsg] = useState("");
  const [importing, setImporting] = useState(false);
  const codesExistants = new Set(products.map((p) => String(p.reference || "").trim()));
  const aImporter = CATALOGUE_INITIAL.filter(([code]) => !codesExistants.has(code));
  const importerCatalogue = async () => {
    if (aImporter.length === 0 || importing) return;
    setImporting(true);
    try {
      const nouveaux = aImporter.map(([code, libelle]) => ({
        id: uid(),
        nom: libelle,
        rayons: [],
        reference: code,
        origine: "",
        allergenes: "",
        description: "",
        dlc: "",
        addedBy: me?.name || "Import",
        history: [],
      }));
      await saveProducts([...products, ...nouveaux]);
      setImportMsg(`${nouveaux.length} produits ajoutés.`);
    } catch (e) {
      setImportMsg("Erreur pendant l'import, rien n'a été perdu. Réessaie.");
    }
    setImporting(false);
  };
  return (
    <div>
      <SauvegardesAuto me={me} />
      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-2">
          Importer le catalogue (codes + libellés)
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 mb-3">
          {CATALOGUE_INITIAL.length} articles dans la liste · {aImporter.length} pas encore dans l'app (les codes déjà présents sont ignorés).
        </div>
        <button
          onClick={importerCatalogue}
          disabled={aImporter.length === 0 || importing}
          style={{ background: COLORS.vertClair, opacity: aImporter.length === 0 || importing ? 0.5 : 1 }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium"
        >
          {importing ? "Import en cours…" : aImporter.length === 0 ? "Catalogue déjà importé" : `Importer ${aImporter.length} produits`}
        </button>
        {importMsg && (
          <div style={{ color: COLORS.vert }} className="text-xs mt-2">
            {importMsg}
          </div>
        )}
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Télécharge une copie de tes données dans un fichier Excel, au cas où la base poserait un problème.
      </div>
      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-2">
          Contenu de la sauvegarde
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-70 mb-3">
          {products.length} produit{products.length > 1 ? "s" : ""} · {tasks.length} tâche{tasks.length > 1 ? "s" : ""} ·{" "}
          {inventaires.length} inventaire{inventaires.length > 1 ? "s" : ""}
        </div>
        <button
          onClick={() => {
            exportSauvegardeExcel(products, tasks, inventaires);
            try {
              localStorage.setItem("lastBackupAt", String(Date.now()));
            } catch (e) {}
            setFait(`Sauvegarde générée le ${new Date().toLocaleString("fr-FR")}`);
          }}
          style={{ background: COLORS.vert }}
          className="w-full text-white rounded-lg py-2.5 text-sm font-medium flex items-center justify-center gap-2"
        >
          <Download size={16} /> Télécharger la sauvegarde (Excel)
        </button>
        {fait && (
          <div style={{ color: COLORS.vert }} className="text-xs mt-2">
            {fait}
          </div>
        )}
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
        Les mots de passe et les comptes ne sont pas inclus.
      </div>
    </div>
  );
}

function PrioriteTasksManager({ me, tasks, taskStatuses, saveTasks }) {
  const [showForm, setShowForm] = useState(false);
  const [label, setLabel] = useState("");
  const [date, setDate] = useState(todayKey());
  const [heure, setHeure] = useState("");
  const [recurrente, setRecurrente] = useState(false);
  const [frequency, setFrequency] = useState("quotidien");
  const [daysOfWeek, setDaysOfWeek] = useState([]);

  const today = todayKey();
  const jourAujourdhui = todayJour();

  const prioritaires = tasks
    .filter((t) => t.priorite)
    .map((t) => ({ ...t, status: getTaskStatus(t, taskStatuses, today), active: isTaskActiveToday(t, today, jourAujourdhui) }))
    .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  const ajouter = async () => {
    if (!label.trim()) return;
    if (recurrente && frequency === "hebdomadaire" && daysOfWeek.length === 0) return;
    const nouvelleTache = {
      id: uid(),
      rayon: "Général",
      label: label.trim(),
      ...(recurrente
        ? { type: "periodique", frequency, daysOfWeek: frequency === "hebdomadaire" ? daysOfWeek : [] }
        : { type: "occasionnelle", date }),
      heure: heure || null,
      assignedTo: [],
      priorite: true,
      addedBy: me.name,
      createdAt: new Date().toISOString(),
    };
    await saveTasks([...tasks, nouvelleTache]);
    setLabel("");
    setHeure("");
    setDate(todayKey());
    setRecurrente(false);
    setFrequency("quotidien");
    setDaysOfWeek([]);
    setShowForm(false);
  };

  const supprimer = async (id) => {
    await saveTasks(tasks.filter((t) => t.id !== id));
  };

  return (
    <div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Les tâches créées ici apparaissent en priorité, pour tout le monde, quel que soit le rayon de chacun.
      </div>

      {!showForm ? (
        <button
          onClick={() => setShowForm(true)}
          style={{ borderColor: COLORS.tomate, color: COLORS.tomate }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mb-4"
        >
          <AlertTriangle size={16} /> Nouvelle tâche prioritaire
        </button>
      ) : (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-4">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.tomate }} className="font-medium text-sm">
              Nouvelle tâche prioritaire
            </div>
            <button onClick={() => setShowForm(false)}>
              <X size={16} />
            </button>
          </div>

          <input
            value={label}
            onChange={(e) => setLabel(e.target.value)}
            placeholder="Ex: Vérifier toutes les DLC avant 18h"
            style={{ borderColor: `${COLORS.tomate}55` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
            autoFocus
          />

          <button
            onClick={() => setRecurrente(!recurrente)}
            style={{
              background: recurrente ? COLORS.tomate : "transparent",
              color: recurrente ? "#fff" : COLORS.ardoise,
              borderColor: `${COLORS.tomate}77`,
            }}
            className="w-full border rounded-lg py-2 text-sm font-medium flex items-center justify-center gap-2 mb-2"
          >
            <Repeat size={14} /> {recurrente ? "Récurrente" : "Rendre récurrente"}
          </button>

          {recurrente && (
            <div className="mb-2">
              <div className="flex gap-2 mb-2">
                {[
                  { id: "quotidien", label: "Tous les jours" },
                  { id: "hebdomadaire", label: "Certains jours" },
                ].map((f) => (
                  <button
                    key={f.id}
                    onClick={() => setFrequency(f.id)}
                    style={{
                      background: frequency === f.id ? COLORS.vert : "transparent",
                      color: frequency === f.id ? "#fff" : COLORS.ardoise,
                      borderColor: `${COLORS.vert}55`,
                    }}
                    className="flex-1 border rounded-full py-1.5 text-xs font-medium"
                  >
                    {f.label}
                  </button>
                ))}
              </div>
              {frequency === "hebdomadaire" && (
                <div className="flex flex-wrap gap-1.5">
                  {JOURS.map((j) => {
                    const actif = daysOfWeek.includes(j);
                    return (
                      <button
                        key={j}
                        onClick={() =>
                          setDaysOfWeek(actif ? daysOfWeek.filter((x) => x !== j) : [...daysOfWeek, j])
                        }
                        style={{
                          background: actif ? COLORS.tomate : COLORS.card,
                          color: actif ? "#fff" : COLORS.ardoise,
                          border: actif ? "none" : "1px solid #EBEBEB",
                        }}
                        className="rounded-full px-3 py-1 text-xs font-medium"
                      >
                        {j}
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
          )}

          <div className="flex gap-2 mb-3">
            {!recurrente && (
              <input
                type="date"
                value={date}
                onChange={(e) => setDate(e.target.value)}
                className="flex-1 border rounded-lg px-3 py-2 text-sm"
              />
            )}
            <input
              type="time"
              value={heure}
              onChange={(e) => setHeure(e.target.value)}
              className="flex-1 border rounded-lg px-3 py-2 text-sm"
            />
          </div>

          <button onClick={ajouter} style={{ background: COLORS.tomate }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Créer la tâche prioritaire
          </button>
        </div>
      )}

      {prioritaires.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune tâche prioritaire pour l'instant.
        </div>
      )}

      {prioritaires.map((t) => (
        <Etiquette key={t.id} accent={COLORS.tomate} className="mb-2 p-3">
          <div className="flex items-center justify-between">
            <div>
              <div
                style={{ color: COLORS.ardoise, textDecoration: t.status.done ? "line-through" : "none" }}
                className="text-sm font-medium"
              >
                {t.label}
              </div>
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
                {t.type === "periodique"
                  ? t.frequency === "quotidien"
                    ? "Tous les jours"
                    : `Chaque ${(t.daysOfWeek || []).join(", ")}`
                  : new Date(t.date).toLocaleDateString("fr-FR")}
                {t.heure ? ` à ${t.heure}` : ""} · {t.status.done ? "Faite" : t.active ? "Active aujourd'hui" : "À venir"}
              </div>
            </div>
            <button onClick={() => supprimer(t.id)} className="opacity-40 hover:opacity-100 shrink-0">
              <Trash2 size={14} color={COLORS.tomate} />
            </button>
          </div>
        </Etiquette>
      ))}
    </div>
  );
}

// ─────────────────────────────────────────────────────────────
// Attribution rapide des rayons : on passe les articles un par un,
// on touche les rayons voulus, puis « Suivant » enregistre et avance.
// ─────────────────────────────────────────────────────────────
function AttributionRayonsManager({ me, products, saveProducts, rayonsVersion }) {
  const [filtre, setFiltre] = useState("sans");
  const [recherche, setRecherche] = useState("");
  const [file, setFile] = useState(null); // ids des articles à traiter, figés au démarrage
  const [index, setIndex] = useState(0);
  const [selection, setSelection] = useState([]);
  const [derniere, setDerniere] = useState([]);
  const [nbModifies, setNbModifies] = useState(0);
  const [saving, setSaving] = useState(false);

  const trier = (liste) => [...liste].sort((a, b) => (a.nom || "").localeCompare(b.nom || "", "fr", { sensitivity: "base" }));
  const candidats = trier(
    products.filter((p) => {
      if (filtre === "sans" && getProductRayons(p).length > 0) return false;
      const s = recherche.trim().toLowerCase();
      if (s && !(p.nom || "").toLowerCase().includes(s) && !(p.reference || "").toLowerCase().includes(s)) return false;
      return true;
    })
  );
  const sansRayonCount = products.filter((p) => getProductRayons(p).length === 0).length;

  const courantId = file ? file[index] : null;
  const courant = courantId ? products.find((p) => p.id === courantId) : null;

  const ouvrir = (ids, i = 0) => {
    setFile(ids);
    setIndex(i);
    const p = products.find((x) => x.id === ids[i]);
    setSelection(p ? [...getProductRayons(p)] : []);
  };
  const aller = (i) => {
    if (!file) return;
    if (i >= file.length) {
      setFile(null);
      return;
    }
    const j = Math.max(0, i);
    setIndex(j);
    const p = products.find((x) => x.id === file[j]);
    setSelection(p ? [...getProductRayons(p)] : []);
  };

  const enregistrer = async () => {
    if (!courant) return;
    const avant = getProductRayons(courant);
    const pareil = avant.length === selection.length && avant.every((r) => selection.includes(r));
    if (pareil) return;
    setSaving(true);
    const next = products.map((p) => {
      if (p.id !== courant.id) return p;
      const updated = { ...p, rayons: [...selection] };
      delete updated.rayon;
      updated.history = [
        ...(p.history || []),
        { date: new Date().toISOString(), author: me.name, changes: [{ champ: "Rayons", avant: avant.join(", ") || "—", apres: selection.join(", ") || "—" }] },
      ];
      return updated;
    });
    await saveProducts(next);
    setNbModifies((n) => n + 1);
    if (selection.length) setDerniere([...selection]);
    setSaving(false);
  };

  const suivant = async () => {
    await enregistrer();
    aller(index + 1);
  };
  const precedent = async () => {
    await enregistrer();
    aller(index - 1);
  };
  const basculer = (r) => setSelection((s) => (s.includes(r) ? s.filter((x) => x !== r) : [...s, r]));
  // « LS » = tous les rayons sauf le Stand
  const rayonsLS = RAYONS.filter((r) => r.trim().toLowerCase() !== "stand");
  const lsActif = rayonsLS.length > 0 && rayonsLS.every((r) => selection.includes(r));
  const basculerLS = () =>
    setSelection((s) => (lsActif ? s.filter((x) => !rayonsLS.includes(x)) : [...new Set([...s, ...rayonsLS])]));

  const chip = (actif) => ({
    background: actif ? COLORS.vert : COLORS.card,
    color: actif ? "#fff" : COLORS.ardoise,
    border: `1px solid ${actif ? COLORS.vert : "#E0E0E0"}`,
  });

  // ── Écran de départ ──
  if (!file) {
    return (
      <div>
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-4">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-semibold mb-1 flex items-center gap-2">
            <Tags size={15} color={COLORS.vert} /> Attribuer les rayons, article par article
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
            Les articles défilent un par un : touche un ou plusieurs rayons, puis « Suivant ». Chaque article est enregistré au passage.
          </div>
          {nbModifies > 0 && (
            <div style={{ background: `${COLORS.vertClair}18`, color: COLORS.vertClair }} className="rounded-xl px-3 py-2 text-xs font-medium mb-3">
              Série terminée : {nbModifies} article{nbModifies > 1 ? "s" : ""} mis à jour ✓
            </div>
          )}
          <div className="flex gap-2 mb-3">
            {[
              ["sans", `Sans rayon (${sansRayonCount})`],
              ["tous", `Tous (${products.length})`],
            ].map(([id, lab]) => (
              <button key={id} onClick={() => setFiltre(id)} className="flex-1 rounded-xl py-2 text-xs font-semibold" style={chip(filtre === id)}>
                {lab}
              </button>
            ))}
          </div>
          <div className="flex items-center gap-2 rounded-xl px-3 mb-3" style={{ background: COLORS.creme, border: "1px solid #EBEBEB" }}>
            <Search size={15} color="#717171" />
            <input
              value={recherche}
              onChange={(e) => setRecherche(e.target.value)}
              placeholder="Filtrer par nom ou référence…"
              className="flex-1 bg-transparent py-2.5 text-base outline-none"
              style={{ color: COLORS.ardoise }}
            />
          </div>
          <button
            disabled={candidats.length === 0}
            onClick={() => {
              setNbModifies(0);
              ouvrir(candidats.map((p) => p.id));
            }}
            style={{ background: COLORS.vert, opacity: candidats.length ? 1 : 0.4 }}
            className="w-full text-white rounded-xl py-3 text-sm font-semibold"
          >
            {candidats.length ? `Commencer (${candidats.length} article${candidats.length > 1 ? "s" : ""})` : "Aucun article à traiter"}
          </button>
        </div>

        {candidats.length > 0 && (
          <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-2">
            {candidats.slice(0, 200).map((p, i) => (
              <button
                key={p.id}
                onClick={() => {
                  setNbModifies(0);
                  ouvrir(candidats.map((x) => x.id), i);
                }}
                className="w-full text-left px-2 py-2 rounded-lg flex items-center justify-between gap-2"
                style={{ color: COLORS.ardoise }}
              >
                <span className="text-sm truncate">{p.nom}</span>
                <span className="text-[11px] shrink-0" style={{ color: getProductRayons(p).length ? "#717171" : COLORS.tomate }}>
                  {getProductRayons(p).join(", ") || "sans rayon"}
                </span>
              </button>
            ))}
            {candidats.length > 200 && (
              <div className="text-xs text-center py-2" style={{ color: "#717171" }}>
                + {candidats.length - 200} autres (affine avec la recherche)
              </div>
            )}
          </div>
        )}
      </div>
    );
  }

  // ── Écran article par article ──
  const total = file.length;
  return (
    <div>
      <div className="flex items-center justify-between mb-2">
        <button onClick={async () => { await enregistrer(); setFile(null); }} className="text-xs font-medium flex items-center gap-1" style={{ color: COLORS.vert }}>
          <ChevronLeft size={14} /> Terminer
        </button>
        <span className="text-xs font-semibold" style={{ color: COLORS.ardoise }}>
          {index + 1} / {total}
        </span>
      </div>
      <div className="h-1.5 rounded-full mb-4 overflow-hidden" style={{ background: "#EBEBEB" }}>
        <div className="h-full rounded-full" style={{ width: `${((index + 1) / total) * 100}%`, background: COLORS.vert, transition: "width .2s" }} />
      </div>

      {!courant ? (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-60 text-center py-8">
          Cet article a été supprimé entre-temps.
          <button onClick={() => aller(index + 1)} className="block mx-auto mt-3 font-semibold" style={{ color: COLORS.vert }}>
            Passer au suivant
          </button>
        </div>
      ) : (
        <>
          <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-3">
            <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold leading-tight">
              {courant.nom}
            </div>
            {courant.reference && (
              <div className="text-xs mt-0.5" style={{ color: "#717171" }}>
                Réf. {courant.reference}
              </div>
            )}
            <div className="text-xs mt-2" style={{ color: selection.length ? COLORS.vert : COLORS.tomate }}>
              {!selection.length
                ? "Aucun rayon sélectionné"
                : lsActif
                ? `LS (tous sauf Stand)${selection.some((r) => !rayonsLS.includes(r)) ? " + Stand" : ""}`
                : `Rayon${selection.length > 1 ? "s" : ""} : ${selection.join(", ")}`}
            </div>
          </div>

          {derniere.length > 0 && (
            <button
              onClick={() => setSelection([...derniere])}
              className="w-full rounded-xl py-2 mb-3 text-xs font-semibold flex items-center justify-center gap-1"
              style={{ background: `${COLORS.moutarde}22`, color: COLORS.ardoise }}
            >
              <Repeat size={13} /> Mêmes rayons que le précédent ({rayonsLS.length && rayonsLS.every((r) => derniere.includes(r)) ? "LS" + (derniere.length > rayonsLS.length ? " + Stand" : "") : derniere.join(", ")})
            </button>
          )}

          <button
            onClick={basculerLS}
            className="w-full rounded-xl py-3 mb-2 text-sm font-bold flex items-center justify-center gap-1"
            style={chip(lsActif)}
          >
            {lsActif && <Check size={14} />} LS — tous les rayons sauf le Stand
          </button>
          <div className="grid grid-cols-3 sm:grid-cols-4 gap-2 mb-28">
            {RAYONS.map((r) => (
              <button key={r} onClick={() => basculer(r)} className="rounded-xl py-3 px-1 text-sm font-semibold flex items-center justify-center gap-1" style={chip(selection.includes(r))}>
                {selection.includes(r) && <Check size={14} />}
                <span className="truncate">{r}</span>
              </button>
            ))}
          </div>

          <div className="fixed left-0 right-0 z-30 px-4" style={{ bottom: 64 }}>
            <div className="max-w-2xl lg:max-w-4xl xl:max-w-5xl mx-auto flex gap-2">
              <button
                onClick={precedent}
                disabled={index === 0 || saving}
                className="rounded-xl px-4 py-3 text-sm font-semibold shadow-lg"
                style={{ background: COLORS.card, color: COLORS.ardoise, border: "1px solid #EBEBEB", opacity: index === 0 ? 0.4 : 1 }}
                aria-label="Article précédent"
              >
                <ChevronLeft size={18} />
              </button>
              <button
                onClick={suivant}
                disabled={saving}
                className="flex-1 rounded-xl py-3 text-sm font-semibold text-white shadow-lg flex items-center justify-center gap-1"
                style={{ background: COLORS.vert }}
              >
                {saving ? "Enregistrement…" : index + 1 === total ? "Enregistrer et terminer" : "Suivant"}
                {!saving && <ChevronRight size={18} />}
              </button>
            </div>
          </div>
        </>
      )}
    </div>
  );
}

function ChefMasterTab({ me, employees, saveEmployees, adminCode, saveAdminCode, products, inventaires, tasks, taskStatuses, setTab, rayonsVersion, saveRayonsList, colorsVersion, saveThemeColors, planGrid, savePlanGrid, planStatusColorsVersion, savePlanStatusColors, reapproHistory, rayonGroups, saveRayonGroups, manques, saveManques, saveProducts, saveTasks, demandes, saveDemandes, saveInventaires, casse, saveCasse }) {
  const isChef = me.role === "Chef";
  const [unlocked, setUnlocked] = useState(isChef);
  const [unlockCodeInput, setUnlockCodeInput] = useState("");
  const [unlockError, setUnlockError] = useState("");
  const [checkingUnlock, setCheckingUnlock] = useState(!isChef);

  useEffect(() => {
    if (isChef) {
      setCheckingUnlock(false);
      return;
    }
    (async () => {
      const saved = await storageGet(`chefmasterUnlocked_${me.name}`, false);
      if (saved) setUnlocked(true);
      setCheckingUnlock(false);
    })();
  }, [isChef, me.name]);

  const tryUnlock = async () => {
    setUnlockError("");
    if (!adminCode) {
      setUnlockError("Aucun code chef n'a encore été généré. Demande au chef de le générer depuis son profil.");
      return;
    }
    if (unlockCodeInput.trim() !== adminCode) {
      setUnlockError("Code chef incorrect.");
      return;
    }
    setUnlocked(true);
    await storageSet(`chefmasterUnlocked_${me.name}`, true, false);
  };

  const [view, setView] = useState("comptes");
  const [showForm, setShowForm] = useState(false);
  const [form, setForm] = useState({ nom: "", rayon: RAYONS[0], role: "Employé", password: "", passwordConfirm: "" });
  const [error, setError] = useState("");
  const [message, setMessage] = useState("");
  const [codeRevealed, setCodeRevealed] = useState(false);

  const resetForm = () => setForm({ nom: "", rayon: RAYONS[0], role: "Employé", password: "", passwordConfirm: "" });

  const creerCompte = async () => {
    setError("");
    setMessage("");
    const nom = form.nom.trim();
    if (!nom || !form.password) {
      setError("Prénom et mot de passe requis.");
      return;
    }
    if (employees.some((e) => e.name.toLowerCase() === nom.toLowerCase())) {
      setError("Ce prénom est déjà utilisé.");
      return;
    }
    if (form.password !== form.passwordConfirm) {
      setError("Les deux mots de passe ne correspondent pas.");
      return;
    }
    const pwdHash = await hashPassword(form.password);
    const nouveau = {
      id: uid(),
      name: nom,
      rayon: form.rayon,
      role: form.role,
      pwdHash,
      mdpV: 1,
    };
    await saveEmployees([...employees, nouveau]);
    setMessage(`Compte créé pour ${nom}.`);
    resetForm();
    setShowForm(false);
  };

  const updateRayon = async (id, rayon) => {
    await saveEmployees(employees.map((e) => (e.id === id ? { ...e, rayon } : e)));
  };

  const updateRole = async (id, role) => {
    await saveEmployees(employees.map((e) => (e.id === id ? { ...e, role } : e)));
  };

  const removeEmployee = async (id) => {
    await saveEmployees(employees.filter((e) => e.id !== id));
  };

  const resetMdp = async (e) => {
    if (!window.confirm(`Remettre le mot de passe de ${e.name} à « testa » ? Il devra en choisir un nouveau à sa prochaine connexion.`)) return;
    const h = await hashPassword("testa");
    await saveEmployees(employees.map((x) => (x.id === e.id ? { ...x, pwdHash: h, mdpV: 1 } : x)));
  };

  const regenerateAdminCode = async () => {
    const code = generateAdminCode();
    await saveAdminCode(code);
    setCodeRevealed(true);
    setMessage("Nouveau code chef généré.");
  };

  if (checkingUnlock) {
    return null;
  }

  if (!unlocked) {
    return (
      <div>
        <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-1 flex items-center gap-2">
          <Settings size={18} color={COLORS.vert} /> Chefmaster
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
          Accès réservé au chef et au second, avec le code chef.
        </div>
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4">
          <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
            Code chef
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
            Entre le code chef pour déverrouiller Chefmaster sur cet appareil.
          </div>
          <input
            value={unlockCodeInput}
            onChange={(e) => setUnlockCodeInput(e.target.value)}
            placeholder="Code à 6 chiffres"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
            onKeyDown={(e) => e.key === "Enter" && tryUnlock()}
          />
          {unlockError && (
            <div style={{ color: COLORS.tomate }} className="text-xs mb-2 flex items-center gap-1">
              <AlertTriangle size={12} /> {unlockError}
            </div>
          )}
          <button onClick={tryUnlock} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Déverrouiller
          </button>
        </div>
      </div>
    );
  }

  return (
    <div>
      <div style={{ fontFamily: "'Poppins', sans-serif", color: COLORS.ardoise }} className="text-lg font-bold mb-1 flex items-center gap-2">
        <Settings size={18} color={COLORS.vert} /> Chefmaster
      </div>
      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-4">
        Gestion des comptes, des rayons et des rapports — réservé au chef
      </div>

      <div className="flex gap-2 mb-5 flex-wrap">
        <button
          onClick={() => setView("comptes")}
          style={{
            background: view === "comptes" ? COLORS.vert : "transparent",
            color: view === "comptes" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Users size={13} /> Comptes
        </button>
        <button
          onClick={() => setView("rapports")}
          style={{
            background: view === "rapports" ? COLORS.vert : "transparent",
            color: view === "rapports" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <FileText size={13} /> Rapports
        </button>
        <button
          onClick={() => setView("suivi")}
          style={{
            background: view === "suivi" ? COLORS.vert : "transparent",
            color: view === "suivi" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <ClipboardList size={13} /> Suivi
        </button>
        <button
          onClick={() => setView("rayons")}
          style={{
            background: view === "rayons" ? COLORS.vert : "transparent",
            color: view === "rayons" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <MapPin size={13} /> Rayons
        </button>
        <button
          onClick={() => setView("attribution")}
          style={{
            background: view === "attribution" ? COLORS.vert : "transparent",
            color: view === "attribution" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1 whitespace-nowrap"
        >
          <Tags size={13} /> Attribuer rayons
        </button>
        <button
          onClick={() => setView("couleurs")}
          style={{
            background: view === "couleurs" ? COLORS.vert : "transparent",
            color: view === "couleurs" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Palette size={13} /> Couleurs
        </button>
        <button
          onClick={() => setView("plan")}
          style={{
            background: view === "plan" ? COLORS.vert : "transparent",
            color: view === "plan" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <MapPin size={13} /> Plan
        </button>
        <button
          onClick={() => setView("groupes")}
          style={{
            background: view === "groupes" ? COLORS.vert : "transparent",
            color: view === "groupes" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Layers size={13} /> Groupes
        </button>
        <button
          onClick={() => setView("tg")}
          style={{
            background: view === "tg" ? COLORS.vert : "transparent",
            color: view === "tg" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Barcode size={13} /> TG
        </button>
        <button
          onClick={() => setView("priorites")}
          style={{
            background: view === "priorites" ? COLORS.tomate : "transparent",
            color: view === "priorites" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.tomate}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <AlertTriangle size={13} /> Priorités
        </button>
        <button
          onClick={() => setView("inventaires")}
          style={{
            background: view === "inventaires" ? COLORS.moutarde : "transparent",
            color: view === "inventaires" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.moutarde}77`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <ClipboardList size={13} /> Inventaires
        </button>
        <button
          onClick={() => setView("casse")}
          style={{
            background: view === "casse" ? COLORS.tomate : "transparent",
            color: view === "casse" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.tomate}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Trash2 size={13} /> Casse
        </button>
        <button
          onClick={() => setView("stock")}
          style={{
            background: view === "stock" ? COLORS.vertClair : "transparent",
            color: view === "stock" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vertClair}77`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Package size={13} /> Stock
        </button>
        <button
          onClick={() => setView("ddm")}
          style={{
            background: view === "ddm" ? COLORS.tomate : "transparent",
            color: view === "ddm" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.tomate}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Clock size={13} /> DDM
        </button>
        <button
          onClick={() => setView("bilan")}
          style={{
            background: view === "bilan" ? COLORS.vert : "transparent",
            color: view === "bilan" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <TrendingUp size={13} /> Bilan
        </button>
        <button
          onClick={() => setView("sauvegarde")}
          style={{
            background: view === "sauvegarde" ? COLORS.vert : "transparent",
            color: view === "sauvegarde" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.vert}55`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <Download size={13} /> Sauvegarde
        </button>
        <button
          onClick={() => setView("demandes")}
          style={{
            background: view === "demandes" ? COLORS.moutarde : "transparent",
            color: view === "demandes" ? "#fff" : COLORS.ardoise,
            borderColor: `${COLORS.moutarde}77`,
          }}
          className="flex-1 border rounded-full py-1.5 text-xs font-medium flex items-center justify-center gap-1"
        >
          <MessageSquare size={13} /> Demandes
          {(demandes || []).filter((d) => !d.traitee).length > 0 && (
            <span
              style={{ background: COLORS.tomate }}
              className="text-white rounded-full text-[10px] px-1.5 leading-4"
            >
              {(demandes || []).filter((d) => !d.traitee).length}
            </span>
          )}
        </button>
      </div>

      {view === "casse" && (
        <ErrorBoundary>
          <CasseManager me={me} casse={casse} saveCasse={saveCasse} />
        </ErrorBoundary>
      )}

      {view === "stock" && (
        <ErrorBoundary>
          <StockManager me={me} products={products} saveProducts={saveProducts} manques={manques} />
        </ErrorBoundary>
      )}

      {view === "ddm" && (
        <ErrorBoundary>
          <DdmManager me={me} products={products} saveProducts={saveProducts} tasks={tasks} saveTasks={saveTasks} casse={casse} saveCasse={saveCasse} />
        </ErrorBoundary>
      )}

      {view === "bilan" && (
        <ErrorBoundary>
          <BilanManager me={me} employees={employees} tasks={tasks} taskStatuses={taskStatuses} manques={manques} products={products} />
        </ErrorBoundary>
      )}

      {view === "sauvegarde" && <SauvegardeManager products={products} tasks={tasks} inventaires={inventaires} saveProducts={saveProducts} me={me} />}

      {view === "inventaires" && (
        <ErrorBoundary>
          <InventairesAssignManager me={me} employees={employees} inventaires={inventaires} saveInventaires={saveInventaires} />
        </ErrorBoundary>
      )}

      {view === "demandes" && <DemandesManager demandes={demandes || []} saveDemandes={saveDemandes} />}

      {view === "priorites" && (
        <ErrorBoundary>
          <PrioriteTasksManager me={me} tasks={tasks} taskStatuses={taskStatuses} saveTasks={saveTasks} />
        </ErrorBoundary>
      )}

      {view === "rapports" && (
        <RapportsTab
          products={products}
          inventaires={inventaires}
          setTab={setTab}
          employees={employees}
          tasks={tasks}
          taskStatuses={taskStatuses}
          reapproHistory={reapproHistory}
          manques={manques}
          saveManques={saveManques}
        />
      )}

      {view === "suivi" && <SuiviEquipeTab employees={employees} tasks={tasks} taskStatuses={taskStatuses} />}

      {view === "rayons" && <RayonsManager rayonsVersion={rayonsVersion} saveRayonsList={saveRayonsList} />}

      {view === "attribution" && (
        <ErrorBoundary>
          <AttributionRayonsManager me={me} products={products} saveProducts={saveProducts} rayonsVersion={rayonsVersion} />
        </ErrorBoundary>
      )}

      {view === "groupes" && <RayonGroupsManager rayonGroups={rayonGroups} saveRayonGroups={saveRayonGroups} />}

      {view === "tg" && (
        <ErrorBoundary>
          <TGManager
            me={me}
            products={products}
            saveProducts={saveProducts}
            tasks={tasks}
            saveTasks={saveTasks}
            rayonsVersion={rayonsVersion}
            saveRayonsList={saveRayonsList}
          />
        </ErrorBoundary>
      )}

      {view === "couleurs" && (
        <CouleursManager
          colorsVersion={colorsVersion}
          saveThemeColors={saveThemeColors}
          planStatusColorsVersion={planStatusColorsVersion}
          savePlanStatusColors={savePlanStatusColors}
        />
      )}

      {view === "plan" && <PlanGridManager planGrid={planGrid} savePlanGrid={savePlanGrid} />}

      {view === "comptes" && (
        <>

      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-5">
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
          Code chef
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
          Demandé pour prendre un poste autre qu'Employé à l'inscription.
        </div>
        {adminCode ? (
          <div className="flex items-center gap-2 mb-3">
            <div
              style={{ background: `${COLORS.vert}18`, color: COLORS.vert, letterSpacing: 3 }}
              className="flex-1 rounded-lg px-3 py-2 text-sm font-mono font-semibold text-center"
            >
              {codeRevealed ? adminCode : "••••••"}
            </div>
            <button
              onClick={() => setCodeRevealed(!codeRevealed)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="border rounded-lg px-3 py-2 text-xs font-medium"
            >
              {codeRevealed ? "Cacher" : "Voir"}
            </button>
          </div>
        ) : (
          <div style={{ color: COLORS.tomate }} className="text-xs mb-3">
            Aucun code généré pour l'instant.
          </div>
        )}
        <button onClick={regenerateAdminCode} style={{ background: COLORS.moutarde }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
          {adminCode ? "Générer un nouveau code" : "Générer le code chef"}
        </button>
      </div>

      {!showForm ? (
        <button
          onClick={() => setShowForm(true)}
          style={{ borderColor: COLORS.vert, color: COLORS.vert }}
          className="w-full border-2 border-dashed rounded-xl py-3 flex items-center justify-center gap-2 text-sm font-medium mb-5"
        >
          <UserPlus size={16} /> Créer un compte
        </button>
      ) : (
        <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-5">
          <div className="flex justify-between items-center mb-3">
            <div style={{ color: COLORS.vert }} className="font-medium text-sm">
              Nouveau compte
            </div>
            <button onClick={() => setShowForm(false)}>
              <X size={16} />
            </button>
          </div>

          <input
            value={form.nom}
            onChange={(e) => setForm({ ...form, nom: e.target.value })}
            placeholder="Prénom"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />

          <select
            value={form.rayon}
            onChange={(e) => setForm({ ...form, rayon: e.target.value })}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
          >
            {RAYONS.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>

          <select
            value={form.role}
            onChange={(e) => setForm({ ...form, role: e.target.value })}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm"
          >
            {ROLES.map((r) => (
              <option key={r} value={r}>
                {r}
              </option>
            ))}
          </select>

          <input
            type="password"
            value={form.password}
            onChange={(e) => setForm({ ...form, password: e.target.value })}
            placeholder="Mot de passe"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-2 text-sm outline-none"
          />
          <input
            type="password"
            value={form.passwordConfirm}
            onChange={(e) => setForm({ ...form, passwordConfirm: e.target.value })}
            placeholder="Confirme le mot de passe"
            style={{ borderColor: `${COLORS.vert}33` }}
            className="w-full border rounded-lg px-3 py-2 mb-3 text-sm outline-none"
          />

          <button onClick={creerCompte} style={{ background: COLORS.vert }} className="w-full text-white rounded-lg py-2 text-sm font-medium">
            Créer le compte
          </button>
        </div>
      )}

      {error && (
        <div style={{ color: COLORS.tomate }} className="text-xs mb-3 flex items-center gap-1">
          <AlertTriangle size={12} /> {error}
        </div>
      )}
      {message && (
        <div style={{ color: COLORS.vertClair }} className="text-xs mb-3">
          {message}
        </div>
      )}

      <div style={{ color: COLORS.ardoise }} className="text-xs font-semibold uppercase tracking-wide opacity-50 mb-2">
        Équipe ({employees.length})
      </div>

      {employees.filter(estVisible).map((e) => (
        <Etiquette key={e.id} accent={COLORS.vert} className="mb-2 p-3">
          <div className="flex items-center justify-between mb-2">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium flex items-center gap-1">
              {e.role === "Chef" && <Crown size={12} color={COLORS.moutarde} />}
              {e.name}
            </div>
            <div className="flex items-center gap-3">
              {(me.role === "Chef" || (e.role || "Employé") === "Employé") && e.name !== me.name && (
                <button onClick={() => resetMdp(e)} style={{ color: COLORS.vert }} className="text-[11px] underline">
                  Réinit. mot de passe
                </button>
              )}
              <button onClick={() => removeEmployee(e.id)} className="opacity-40 hover:opacity-100">
                <Trash2 size={14} color={COLORS.tomate} />
              </button>
            </div>
          </div>
          <div className="flex gap-2">
            <select
              value={e.rayon}
              onChange={(ev) => updateRayon(e.id, ev.target.value)}
              className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
            >
              {RAYONS.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
            <select
              value={e.role || "Employé"}
              onChange={(ev) => updateRole(e.id, ev.target.value)}
              className="flex-1 border rounded-lg px-2 py-1.5 text-xs"
            >
              {ROLES.map((r) => (
                <option key={r} value={r}>
                  {r}
                </option>
              ))}
            </select>
          </div>
        </Etiquette>
      ))}
        </>
      )}
    </div>
  );
}

function RapportsTab({ products, inventaires, setTab, employees, tasks, taskStatuses, reapproHistory, manques, saveManques }) {
  const [expandedId, setExpandedId] = useState(null);
  const [selectedEmployeeId, setSelectedEmployeeId] = useState("");
  const historique = inventaires
    .filter((iv) => iv.status === "terminé")
    .sort((a, b) => new Date(b.dateFin) - new Date(a.dateFin));
  const historiqueReappro = [...(reapproHistory || [])].sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  const manquesNonResolus = [...(manques || [])]
    .filter((m) => !m.resolved)
    .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));

  const resoudreManque = async (id) => {
    await saveManques((manques || []).map((m) => (m.id === id ? { ...m, resolved: true } : m)));
  };

  const selectedEmployee = employees.find((e) => e.id === selectedEmployeeId);
  const tachesFaitesEmploye = selectedEmployee
    ? taskStatuses
        .filter((ts) => ts.done && ts.doneBy === selectedEmployee.name)
        .map((ts) => {
          const task = tasks.find((t) => t.id === ts.taskId);
          return {
            id: `${ts.taskId}-${ts.date}`,
            date: ts.date,
            label: task ? task.label : "Tâche supprimée",
            rayon: task ? task.rayon : "—",
          };
        })
        .sort((a, b) => new Date(b.date) - new Date(a.date))
    : [];
  const tachesEnCoursEmploye = selectedEmployee
    ? taskStatuses.filter((ts) => !ts.done && ts.claimedBy === selectedEmployee.name).length
    : 0;

  return (
    <div>
      <div style={{ background: COLORS.card, border: "1px solid #EBEBEB" }} className="rounded-2xl p-4 mb-5">
        <div style={{ color: COLORS.ardoise }} className="text-sm font-medium mb-1">
          Rapport de suivi par employé
        </div>
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
          Choisis un employé pour voir tout son historique de tâches faites.
        </div>
        <select
          value={selectedEmployeeId}
          onChange={(e) => setSelectedEmployeeId(e.target.value)}
          style={{ borderColor: `${COLORS.vert}33` }}
          className="w-full border rounded-lg px-3 py-2 text-sm outline-none"
        >
          <option value="">Choisir un employé…</option>
          {[...employees]
            .sort((a, b) => a.name.localeCompare(b.name))
            .map((e) => (
              <option key={e.id} value={e.id}>
                {e.name}
              </option>
            ))}
        </select>

        {selectedEmployee && (
          <div className="mt-4">
            <div className="flex items-center justify-between mb-3">
              <div style={{ color: COLORS.ardoise }} className="text-sm font-medium flex items-center gap-1.5">
                {selectedEmployee.role === "Chef" && <Crown size={12} color={COLORS.moutarde} />}
                {selectedEmployee.name}
                {tachesFaitesEmploye.length > 0 && (
                  <span className="flex items-center gap-1 ml-1">
                    <button
                      onClick={() => printRapportEmployePDF(selectedEmployee, tachesFaitesEmploye)}
                      style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                      className="border rounded-md p-1"
                      aria-label="Exporter en PDF"
                    >
                      <Printer size={12} />
                    </button>
                    <button
                      onClick={() => downloadRapportEmployeExcel(selectedEmployee, tachesFaitesEmploye)}
                      style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                      className="border rounded-md p-1"
                      aria-label="Exporter en Excel"
                    >
                      <FileSpreadsheet size={12} />
                    </button>
                  </span>
                )}
              </div>
              <span
                style={{ background: `${COLORS.vert}18`, color: COLORS.vert }}
                className="text-[10px] font-medium px-2 py-0.5 rounded"
              >
                {selectedEmployee.rayon || "—"}
              </span>
            </div>

            <div className="flex gap-2 mb-3">
              <div style={{ background: `${COLORS.vertClair}15` }} className="flex-1 rounded-lg p-2 text-center">
                <div style={{ color: COLORS.vertClair }} className="text-lg font-bold">
                  {tachesFaitesEmploye.length}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-[10px] opacity-60">
                  tâches faites (total)
                </div>
              </div>
              <div style={{ background: `${COLORS.moutarde}15` }} className="flex-1 rounded-lg p-2 text-center">
                <div style={{ color: COLORS.moutarde }} className="text-lg font-bold">
                  {tachesEnCoursEmploye}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-[10px] opacity-60">
                  en cours actuellement
                </div>
              </div>
            </div>

            {tachesFaitesEmploye.length === 0 ? (
              <div style={{ color: COLORS.ardoise }} className="text-xs opacity-40 italic">
                Aucune tâche terminée enregistrée pour cet employé.
              </div>
            ) : (
              <div className="max-h-64 overflow-y-auto">
                {tachesFaitesEmploye.map((t) => (
                  <div key={t.id} className="flex items-center justify-between py-1.5" style={{ borderBottom: "1px solid #EBEBEB" }}>
                    <div>
                      <div style={{ color: COLORS.ardoise }} className="text-xs font-medium">
                        {t.label}
                      </div>
                      <div style={{ color: COLORS.ardoise }} className="text-[10px] opacity-50">
                        {t.rayon}
                      </div>
                    </div>
                    <div style={{ color: COLORS.ardoise }} className="text-[10px] opacity-60 shrink-0">
                      {new Date(t.date).toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit", year: "numeric" })}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
        )}
      </div>

      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-3">
        Rapports d'inventaire — réservé au chef
      </div>

      {historique.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucun inventaire terminé pour l'instant.
        </div>
      )}

      {historique.map((iv) => {
        const nbProduits = Object.keys(iv.counts || {}).length;
        return (
          <Etiquette key={iv.id} accent={COLORS.vertClair} className="mb-2 p-3">
            <div
              onClick={() => setExpandedId(expandedId === iv.id ? null : iv.id)}
              className="flex items-center justify-between cursor-pointer"
            >
              <div>
                <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
                  {iv.rayon}
                </div>
                <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
                  {new Date(iv.dateFin).toLocaleString("fr-FR", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })}
                  {" · par "}
                  {iv.startedBy} · {nbProduits} produit{nbProduits > 1 ? "s" : ""} compté{nbProduits > 1 ? "s" : ""}
                </div>
              </div>
            </div>

            {expandedId === iv.id && (
              <div className="mt-2 pt-2" style={{ borderTop: `1px solid ${COLORS.vert}22` }}>
                {Object.entries(iv.counts || {}).map(([pid, qte]) => {
                  const prod = products.find((p) => p.id === pid);
                  return (
                    <div key={pid} style={{ color: COLORS.ardoise }} className="text-xs flex justify-between py-0.5">
                      <span>{prod ? prod.nom : "Produit supprimé"}</span>
                      <span className="font-medium">{qte}</span>
                    </div>
                  );
                })}
              </div>
            )}

            <div className="flex gap-2 mt-2">
              <button
                onClick={() => {
                  printInventoryPDF(iv, products);
                  if (setTab) setTab("accueil");
                }}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
              >
                <Printer size={12} /> PDF
              </button>
              <button
                onClick={() => downloadInventoryExcel(iv, products)}
                style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
                className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
              >
                <FileSpreadsheet size={12} /> Excel
              </button>
            </div>
          </Etiquette>
        );
      })}

      <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mt-6 mb-3">
        Réapprovisionnements réserve
      </div>

      {historiqueReappro.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucune séance de réappro réserve enregistrée pour l'instant.
        </div>
      )}

      {historiqueReappro.map((session) => (
        <Etiquette key={session.id} accent={COLORS.vertClair} className="mb-2 p-3">
          <div className="flex items-center justify-between mb-1">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
              {new Date(session.date).toLocaleDateString("fr-FR", { day: "2-digit", month: "2-digit", year: "numeric" })}
            </div>
            <div style={{ color: COLORS.ardoise }} className="text-xs opacity-50">
              {session.startedBy}
            </div>
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60 mb-2">
            {session.items.length} article{session.items.length > 1 ? "s" : ""} retiré{session.items.length > 1 ? "s" : ""}
          </div>
          <div className="flex gap-2">
            <button
              onClick={() => printReapproSessionPDF(session)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
            >
              <Printer size={12} /> PDF
            </button>
            <button
              onClick={() => downloadReapproSessionExcel(session)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="flex-1 border rounded-lg py-1.5 text-xs font-medium flex items-center justify-center gap-1"
            >
              <FileSpreadsheet size={12} /> Excel
            </button>
          </div>
        </Etiquette>
      ))}

      <div className="flex items-center justify-between mt-6 mb-3">
        <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
          Manques signalés en réserve
        </div>
        {manquesNonResolus.length > 0 && (
          <div className="flex gap-2">
            <button
              onClick={() => printManquesPDF(manquesNonResolus)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="border rounded-lg px-2 py-1 text-xs font-medium flex items-center gap-1"
            >
              <Printer size={11} /> PDF
            </button>
            <button
              onClick={() => downloadManquesExcel(manquesNonResolus)}
              style={{ borderColor: `${COLORS.vert}55`, color: COLORS.vert }}
              className="border rounded-lg px-2 py-1 text-xs font-medium flex items-center gap-1"
            >
              <FileSpreadsheet size={11} /> Excel
            </button>
          </div>
        )}
      </div>

      {manquesNonResolus.length === 0 && (
        <div style={{ color: COLORS.ardoise }} className="text-sm opacity-40 italic">
          Aucun manque signalé pour l'instant.
        </div>
      )}

      {manquesNonResolus.map((m) => (
        <Etiquette key={m.id} accent={COLORS.tomate} className="mb-2 p-3">
          <div className="flex items-center justify-between mb-1">
            <div style={{ color: COLORS.ardoise }} className="text-sm font-medium">
              {m.label}
            </div>
            <button
              onClick={() => resoudreManque(m.id)}
              style={{ color: COLORS.vertClair }}
              className="text-xs font-medium shrink-0"
            >
              Marquer résolu
            </button>
          </div>
          <div style={{ color: COLORS.ardoise }} className="text-xs opacity-60">
            {m.rayon} · signalé le {new Date(m.createdAt).toLocaleDateString("fr-FR")} par {m.reportedBy}
          </div>
        </Etiquette>
      ))}
    </div>
  );
}

// Catalogue initial : [code article, libellé, ventes]
const CATALOGUE_INITIAL = [["8000024410030","RIZ SPECIAL SUSHI PAQUET 1KG",31],["3580281520239","ARACHIDE BLANCHES G/SALEES PQT 500GR",29],["3580280860121","PATE AMANDE BLANCHE SACHET 250 G",18],["3580281232248","MELANGE SALADE NOIX/CRANBERRY/RAISIN BQE 80G B&S",4],["3580281350058","POIS CASSE GRAIN DE FRAIS PAQUET 1KGP",48],["8000775000030","RIZ ROND ITALIE CONTIRISO PAQUET 1KG",22],["3580281665107","OLIVE VERTE ENTIERE SAVINO POT 200 G",7],["3580281665305","OLIVE VERTE DENOYAUTEE SAVINO POT 160 G",73],["8003407167132","CREME DE VINAIGRE BALSAMIQUE BOUTEILLE 25 CL",67],["8423329115132","HUILE D OLIVE VIERGE EXTRA PEDRIZA BTL 1L",50],["3142952505312","CHAIR TOMATE BASILIC L.MARTIN BOITE 400 G",101],["8410313315821","HARICOT ROUGE CIDACOS POT 400 G",81],["6921555509364","NOUILLE INSTANTANEE SAVEUR CURRY 76 GR",40],["4712928343775","MOCHI GATEAU MOU AU SESAME BOITE 210 G",11],["3107400007909","FLEUR DE MAIS PAQUET 350 GR",38],["8002333010000","GRISS D'OR HUILE OLIVE PANEALBA SACHET 250G",165],["8002333010017","GRISS D'OR A L'OLIVE NOIRE PANEALBA SACHET 250G",47],["3700232094118","NECTAR PASSION BOUTEILLE 1 LITRE",34],["8853662040004","SAUCE PIMENT DOUX EXOTIC FOOD 250ML",45],["8853662040066","SAUCE POUR NEMS EXOTIC FOOD BOUTEILLE 250ML",47],["3580281075029","QUINOA BLANC FRANCE GRAIN DE FRAIS PAQUET 500G",37],["8710502154027","COOKIE CHOCOLAT BLANC CRANBERRIES PQT 200G",57],["2608105000000","GUIMAUVE OURSON NOIR VRAC",24],["2608107000008","BONBON HARIBO CROCOPICK VRAC",4],["2600117000009","ARACHIDE CARAMELISEE VRAC",73],["2600108000001","LOUKOUM ASSORTI VRAC",8],["2601454000004","FRUIT CONFIT CLEMENTINE VRAC",24],["2600134000006","NOIX DU BRESIL DECORTIQUEE VRAC",35],["2609800000005","OLIVE CASSEE SAUCE BASILIC VRAC",28],["3164510824024","PRUNEAUX D'AGEN GEANTS 33/44 500 GR CDP",99],["4901002089665","SOUPE MISO TOFU INSTANT KIKKOMAN 30G",8],["6131220000175","DATTE BRANCHEE ALGERIE CAT1 1 KG",67],["3290991001286","MERINGUE VANILLE PAQUET 150 G",56],["3279130104224","STOLLEN PAQUET 500 G",488],["3502490009664","PATE AMANDE TRICOLORE SACHET 250G",17],["8853662005027","NOUILLE DE RIZ EXOTIC FOOD PQT 250G",41],["2600112000004","AMANDE DECORTIQUEE VRAC",41],["2600304000003","MELANGE FRUITS DESHYDRATES EN CUBE VRAC",3],["2609824000005","OLIVE VERTE FARCIE POIVRON VRAC",7],["2600689000001","RECETTE GUIMAUVE",4],["2608143000000","TROLLI JOUBINI ACIDULE VRAC",0],["2600280000004","RECETTE BONBONS VRAC STAND - 1 KG",102],["2600123000000","RECETTE CHOCO MIX STAND",12],["2609845000008","PALIER CHOCOLAT MIX + 500GR",2],["2600115000001","RECETTE TRIO DE FRUITS COQUES VRAC",0],["5414252002753","GAUFRE LIEGEOISE SUCREE AU CHOCOLAT LAIT 325G",17],["3580288085618","BISCUIT CESTINO FOURRE CREME DE NOISETTE 200 GR",74],["3065620027216","PATE OEUFS 721 SPAETZLE FR 250G BELLE ALSAC",10],["8002331004599","PANDORO TRADITIONNEL BOITE 900 GR",151],["3377430003008","BOISSON GAZEUSE SODA SELECTO 1.5 L",14],["3580281280584","NOIX CAJOU NATURELLE 125G SACH RECETTE B&S CUISINE",32],["3580281280287","CRANBERRIES MOITIE DOYPACK 1 RECETTE 125 GR B/S",43],["3580281280065","AMANDE DECORTIQUEE 125G SACH1RECETTE B&S CUISINE",38],["3580281280720","PISTACHE CRUE DEC 100G SACH1RECETTE B&S CUISINE",63],["3580281020098","GALETTES DE MAIS BIO 110G",28],["3580281020104","GALETTES DE RIZ BIO CHOCOLAT NOIR 100G",51],["2609712000001","RECETTE TRIO OLIVE VRAC",37],["3173990060358","BISCUIT BIO PETIT BEURRE ALBON 167G",31],["3330720661036","DELICE FOIEGRASDE CANARD AU PIMENTD'ESPELETTE100GR",31],["3580281223475","DATTE BOUQUET 500 GR ALGERIE",54],["3580281770474","SAUCE FUMET POISSON BEDROS 90 GR",17],["3580281235331","NOISETTE DECORTIQUEE 250G B&S CUISINE",88],["3760010611524","PALETS DE CHOCOLAT BLANC DESSERT 200 GR",21],["3760018853322","SEAU DE POP CORN TOFFEE 400GR",48],["3162050023235","SPECULOOS CONCASSE 125GR",10],["3580281874035","MELANGE INDIEN TIKKA MASSALA POT PET 75 GR BÉDROS",20],["3580281750445","PIMENTS DOUX 720ML. LES COMPTOIRS DE CARTHAGE",14],["2600978000002","RECETTE CHARDON FRAMBOISE / KIRSCH / POIRE",2],["3580282360445","SARDINE HUILE TOURNESOL 125G",35],["3580282930259","CAMARILLO SAUCE FAJITA 430 GR",6],["3198129283262","VIN ROUGE AOP VENTOUX \"LAPILLUS SOLIS\" 75 CL",31],["3760169540089","VIN ROUGE AOP GAILLAC JOUQUE VIEL 75CL",2],["3302950002545","SAUCE AU POIVRE NOIR BOCAL 90 GR",32],["3580282380429","THON MIETTE HUILE 1/5",41],["8413178233378","25 SUCETTES TACHE LANGUE 200G",7],["2609906000008","PALIER MELANGE APERITIF SALE +500 GR",117],["3162050012024","AROME NATUREL DE VANILLE FLACON 20ML",33],["2609914000007","OLIVE VERTE DENOYAUTEE HERBES PROVENCE",28],["3760253670029","VIN ROUGE AOP BEAUJOLAIS-VILLAGES \"VALLIERES\" 75CL",17],["8714975001192","SUCRE BLANC SEMOULE SACHET DOYPACK MI PERLA 750G",134],["3507110014240","VIN BLANC AOC COTEAUX DU LAYON \"AMBROISIE\" 75CL",6],["2600327000004","CRANBERRIES ENTIERES VRAC",14],["3580281020142","GRAINES DE CHIA BIO GRAIN DE FRAIS BIO 250G",88],["8001200027950","PATE ŒUFS LASAGNE 208 AGNESI BTE 500G",16],["3088541001271","MIEL BIO LIQUIDE 375G",18],["8008705026006","LEVURE DE BIERE EN PAILLETTES 60G",4],["3580280775456","CONFITURE DE FIGUE DE MEDITERRANEE 315 GR",35],["2608261000005","OEIL SANGLANT VRAC",0],["3580282816362","NOUILLE SOBA 500G CHAO AN",37],["3580281770467","SAUCE FOND DE VEAU BEDROS 110G",34],["3663559000067","PRUNEAUX MOELLEUX DENOYAUTES CUP 350GR",39],["3580282260394","CHAMPIGNONS EMINCES FRANCE GUSTADEA 230G",1],["3580281920145","HUILE SPECIALE FONDUE BTL 1L",10],["8002333007147","GRISSINI SPACCATINI 5 X 50G",70],["3580281210475","AMANDE POUDRE BIO DOYPACK 100 GR B/S",20],["3580281235263","NOISETTE DECORTIQUEE BIO DOYPACK 125 GR B/S",12],["3663559100309","PRUNEAUX DENOYAUTES TRES GROS CDP 1 KG",37],["3760187782348","DATTES MEDJOUL BIO ISRAEL LARGE BTE 250 GR",24],["3580288085656","BISCUIT STRUDELINI A L'ABRICOT 200 GR",36],["3580280775586","CONFITURE ALLEGEE BIO ABRICOT 255 GR",24],["3580281232712","MELANGE BIEN ETRE DOYPACK BIEN ET BON 200 GR",21],["2609944000008","PALIER MELANGE PEPS + 500 GR",11],["3760338710008","VIN BLANC AOC POUILLY FUMÉ \"BRUNO BLONDELET\" 75CL",18],["3580282297109","MANGUE EN TRANCHES SIROP LEGER 250 GR",17],["3580280748726","PAIN DE MIE GRANDES TRANCHES COMPLET 550 GR",258],["3580280748740","PAIN DE MIE SANS CROUTE NATURE 475 GR",78],["3760020821531","TUILES CREME OIGNONS 170 GR",33],["3185200003017","CROUTON NATURE SACHET 75 GR",220],["3770004616565","BIERE HOPFLOD BLANCHE 75CL",3],["3580281186312","PATES PENNE RIGATE N°31 SAVINO PASTA 500 GR",119],["3580282297116","ANANAS AU SIROP LEGER 340G",36],["3580283512461","PUR JUS ORANGE GOJI ACEROLA BIO 75CL",15],["3580283512416","PUR JUS MULTIFRUITS BIO 75CL",21],["3580283512423","PUR JUS CAROTTE BIO 75CL",63],["3580282264989","VELOUTE AUX LEGUMES VERTS BIO BTL 73CL",28],["3760177141544","DELICE D'ANCHOIS",31],["3580281893302","EPICES VIN CHAUD BEDROS SACHET 50 GR",20],["3580281873137","MELANGE THAÏ POT 85 GR BEDROS",18],["5412535000069","OLIVE BTE 4/4 VERTE DENOYAUTEE 34/37 CARTIER",7],["3580282297123","PECHE AU SIROP LEGER 310 GR",27],["8005172400360","PROSECCO DOC BRUT MAGNUM \"GRIFON\" 150 CL",3],["3399600009214","VIN ROSE AOC TAVEL ACANTALYS 75 CL",5],["3580282260295","CHAMPIGNONS ENTIERS FRANCE 230 GR",29],["3580282930396","KIT FAJITA CAMARILLO 505 GR",10],["3435070021780","BISCUIT ROSE DE REIMS 250 GR",18],["3760230814811","VIN ROUGE AOP CDR PLAN DE DIEU HABEMUS VINUM 75CL",36],["3580281893241","POIVRE NOIR MOULU BEDROS POT 80 GR",13],["8002333018853","SFOGLIETTE OLIVES NOIRE ET VERTE 180 GR",7],["3075310441208","SUCRE COMPLET BIO 500 GR",42],["8719992967599","RIZ GLUANT 1 KG ORIGINE VIETNAM",12],["3580282211037","FAGOTS HARICOTS VERTS 220 GR",19],["3580280748320","PAIN DE MIE TOAST ROND SEIGLE 300 GR",44],["3580282213147","LEGUMES COUSCOUS LA CONSERVERIE FAMILIALE 660 GR",18],["3445720300424","VIN ROSÉ IGP MEDIT \"CABANON DES PINS\" BIB 3L",7],["3580283215928","SNACK DE POIS GOUT CREME OIGNON 60 GR",21],["3580288080804","VELOUTE LEGUMES SOLEIL BIO 73 CL",17],["3580288080828","VELOUTE CHAMPIGNON BIO 73 CL",6],["3580288080989","PUREE D'AMANDE COMPLETE BIO 300 GR",18],["2600247000009","GINGERMAN PATE D'AMANDE ET CHOCOLAT VRAC",2],["3580281899854","SAFRAN POUDRE BEDROS FLACON 0,4G",19],["3580282110903","TOMATE ENTIERE PELEE SAVINO BTE 240G",50],["3580288082020","PETIT POIS EXTRA FIN 445G",157],["3580288082341","DUO DE POIS CASSES GRAIN DE FRAIS PAQUET 500 G",23],["7291008090923","SIROP DE DATTES MEDJOUL 250 GR",8],["2600891000004","TRIO DE CAJOU GS AROMATISEES (RECETTE 1)",11],["3580288080279","FILETS DE THON BLANC GERMON AU NATUREL 160 G",16],["3580288080422","SARDINES HUILE OLIVE BOCAL VERRE 133 G",38],["3580288083171","THYM BRANCHES BIO ETUI 20 G",14],["3580288083614","OIGNON SEMOULE FRANCE FLACON BEDROS 48G",14],["3580288084925","MUESLI AUX SUPERFRUITS BIO 375 GR",21],["3580288084864","ROMARIN FRANCE FLACON BEDROS 20 G",11],["3580288084499","PAPRIKA POT PET BEDROS 90 G",43],["2609903000001","PALIER MELANGE SAMBAHIA + 500 GR",9],["3261570008439","BIÈRE IPA LA DIVINE 6*25CL",20],["3580288086769","TRIO DE SESAME POT 94G BEDROS",55],["3580288087506","PUREE FLOCONS ORIGINE FRANCE 4 X 125G",11],["8007945001057","PRIMO PANE OIGNON 140GR",36],["4792038701009","RENUTE THE ENGLISH BREAKFAST 25 SACHETS 50G",22],["3580288087735","HARICOT NOIR GRAIN DE FRAIS PQT 1 KG",20],["3580288087704","BOISSON GAZEUSE BIO GOUT PAMPLEMOUSSE 75 CL",11],["3173990027542","BISCUIT BIO TABLETTE CHOCO LAIT ALBON 150G",21],["3580288089630","LA BELLE CHIPS CLASSIQUE 350G",27],["3760244111678","EAU MINERALE PETILLANTE VELLEMINFROY 1L",49],["3580288090018","BOISSON AMANDE GRILLEE 1L",23],["3580288090049","BOISSON RIZ 1L",6],["3580288090056","BOISSON SOJA 1L",20],["3305040000865","SEL GROS DE GUERANDE 1KG LE PALUDIER",39],["3580288088848","HARICOT AZUKI GRAIN DE FRAIS 500G",5],["3507110024430","VIN CHENIN BLANC ANJOU AOP L'ATTIRE BOUCHON 75CL",21],["3580288091299","CHIPS CHAUDRON CHEDDAR OIGNON 120 GR",23],["3580288092616","CHIPS A LA TRUFFE 120G",321],["3580288093002","CAFE 100% ARABICA GRAINS 500G",6],["3580288093606","LA BELLE CHIPS VINAIGRE BALSAMIQUE CONFIT D'OIGNON",61],["8719992967360","RIZ SPECIAL SUSHI PAQUET 1KG",5],["3580288094139","PAIN BURGER BUNS BRIOCHE 200G",95],["3580288094368","PAPRIKA FUME BEDROS POT 85G",51],["3563490017677","RAIFORT AU NATUREL POT 200G",8],["8412997000246","MADELEINE MARBREE ARENAS PAQUET 385 G",124],["2600405000001","NOIX DE PECAN GRILLEES SALEES",3],["3336770002577","LIQUEUR FLEUR DE SUREAU BIO 18° 70CL",8],["8018370013652","RISOTTO A LA TOMATE NATURALMENTE 250 GR",10],["8809455631911","NOUILLE UDON INSTANTANEE SAVEUR POULET BOL 173 GR",5],["8002333021723","GRISSINI CORTI ROMARIN 250 GR",42],["3580288094788","AIL DES OURS FLACON BEDROS 7 G",24],["5400265025063","CHOCOLAT NOIR A LA MENTHE 200G",49],["8007080101889","MINI BRUSCHETTA OLIVE 150G",92],["5425001019243","SUCETTES CHOCO LAIT ELAN RENI 25G",96],["3185200001525","CROUTONS OIGNONS SACHET 75G",96],["3580288097864","CURRY VERT BEDROS FLACON 33 GR",12],["3580288098465","PESTO ROQUETTE NOIX 190G",22],["3580288098755","HUILE TOURNESOL BOUTEILLE 1L",84],["3275179133461","SACHET CHOCOLAT GIANDUJA 180G",26],["3580288098878","SAUCE TIKKA MASALA 400G",12],["3580288099486","POIS CASSES CUISSON RAPIDE 400 GRPOIS CASSE CUISSO",12],["3580288099615","MORILLES PNE 160 GR",28],["3580288101424","LUNETTES DE ROMANS A LA FRAISE 350GR",41],["3580288101417","LUNETTES DE ROMANS MYRTILLE 350GR",51],["3279130924648","SACHET MINI LAPIN CHOC LAIT CRISPY 150 GR",1],["3580288101967","LINGUINE CONTI 500 GR",154],["3580288102049","DATTE MEDJOUL MAROC COFFRET 500 GR",11],["5201044012669","LOV LE P'TIT ENCAS CARAMEL CACAHUETE CHOCOLAT 70G",21],["3263620223069","MIEL DE FLEURS PRINTANIERES 250G",8],["3302768101300","SAUCE MARINADE PROVENCALE 135 GR",3],["3580288102551","PATES SPAGHETTI 500 GR SAVINO N°71 CUISSON RAPIDE",45],["3770013130656","KEFIR BIO FRUITS ROUGES 75CL",35],["3580288101127","DOYPACK RISOTTO CHAMPIGNON BIO 220 GR",5],["3580288102803","MELANGE CALIFORNIEN GS 140GR APERO&CO",16],["3580288102902","PISTACHE GRILLEE SANS SEL 100GR APERO&CO",18],["3580288099813","PAIN D'EPICES 500G",38],["3580288099998","BISCUIT LANGUE DE CHAT 200GR",36],["3580288100175","SAUCE ALGERIENNE SQUEEZER 340G",14],["3580288100045","PIPERADE PIMENT D'ESPELETTE LA CONSERV FAM 520G",8],["3261570009207","BIERE BLANCHE LA DIVINE 75CL",7],["3580288100991","BARRE CEREALE CHOCOLAT NOIR 126G",36],["3580288103268","BEURRE DE CACAHUETE CRUNCHY 340G",17],["2609721000009","RECETTE GUIMAUVE CRICK NOIR ET LAIT + 300 GR",9],["2609967000009","OLIVE VERTE FARCIE CITRON VRAC",5],["2600341000004","AMANDES DÉCORTIQUÉES GS VINAIGRE VRAC",0],["2600352000000","NOIX CAJOU GS AROMATISEE AIL NOIR",5],["3445720400001","VIN ROSE IGP MED MATHIS 75CL",7],["3580288103640","BOISSON FERMENTE BIO MYRTILLE POMME BANANE 33 CL",2],["3580288103220","CONFINADE DE TOMATE APERO&CO 115GR",34],["3527904430667","HUILE D'OLIVE VIERGE EXTRA SAVEUR TRUFFE 250 ML",10],["2608311000009","BONBON MAO CROQUI VRAC",0],["4712928344697","MINI MOCHI FRAISE 80G",5],["5901946202747","CORNICHONS AIGRE DOUX VORTUMNUS 410GR",77],["3467263020232","VIN ROUGE AOP MADIRAN CHAT. VIELLA BIO 75CL",10],["5400265043869","TUILES CHOC LAIT CARAMEL 100G",38],["3395503116202","CANDY CANES POMMES FRAISE",105],["3770035612048","FOCCACINE OLIVES NOIRES 200 G",1],["3770035612031","FOCCACINE ROMARIN 200 G",2],["3580288110846","FILETS DE THON HOVE ET TRUFFE NOIRE PNE 130G",11],["3275179133577","CHOC LAIT PRALINE 200G ONE TWIST",2],["3088541021958","MIEL DE FRANCE LIQUIDE 1KG",5],["617241104604","HOUMOUS ZAATAR MEZETE 200G",3],["6194001480412","DOUBLE CONCENTRE DE TOMATE 800G JOUDA TUNISIE",74],["3286110004085","AMANDES TONKA 200G",9],["3286110005600","AMANDES GIANDUJA 200G",1],["8007945001231","PRIMO PANE CROQUANT SESAME 140GR",67],["3760176926517","VIN BLANC AOC ALSACE RIESLING GC OLL WILLER 75CL",11],["2600441000003","NOIX DE CAJOU KRIKRI SOJA VRAC",4],["3436730111995","AOP VIN BLANC BEAUJOLAIS \"B\" 75CL",10],["3701419701973","BIERE TRIPLE 8° PACK 6 * 25CL",10],["3110846292013","PAPILLOTE PRALINEES 360 GR",48],["3517471161187","TRANCHE DE CAKE CITRON PAVOT 80G",23],["3580288113427","MELANGE 3 CHAMPIGNONS BOCAL 30G NON UE",3],["2600449000005","AMANDE GRILLEE MIEL ROMARIN VRAC",0],["2600755000003","MELANGE MULTI WASABI VRAC",9],["3071900001531","SAUPOUDREUSE SUCRE GLACE 500G",14],["3580288107778","CHOCOLAT LAIT COSTA RICA 40% MAISON MONTFEVE 100G",18],["3242611105041","SIROP DE VANILLE 50CL",6],["3580288109888","CRACKER BIO EMMENTAL 200 GR",103],["3580288109925","MINI CRACKER BIO EP QUIN 110G",3],["3580288110310","TORTILLA CHIPS BARBECUE 200G",11],["3580288110280","MADELEINE LONGUE MARBREE MAISON DES DELICES 250GR",57],["3580288111027","TORTILLA CHIPS GUACAMOLE 200G",4],["3580288110297","MINI MOELLEUX MARBRES CHOCOLAT MDD 150G",11],["3580288106474","PUR JUS CLEMENTINE PET 1L",8],["3580288108515","2 BAGUETTES PRECUITES 250G",14],["3580288109000","MEZZI RIGATONI CONTI 500 GR",123],["8005110001772","SAUCE TOMATE PIZZUTELLO 400G MUTTI ITALIE",28],["4792038107016","LAIT DE COCO 400ML BIO",89],["8005221304489","FOCACCINE ROMARIN 100G",11],["3580288109536","CONCHIGLIONI CONTI 500GR",39],["3580288109345","CHIPS ONDULEES BBQ 120G",37],["8411547214324","EAU MINERALE SOLAN DE CABRAS 50CL",53],["5410641601422","SAUCE PICCALILLI BISTER BOCAL 250GR",19],["3580288111270","BOISSON VITALITE 1L VERRE",3],["3337739008609","RAVIOLI AUX LEGUMES 650 G",3],["2609728000002","MELANGE D'OLIVES DENOY SAVEURS DU SOLEIL VRAC",9],["8002331002274","PANETTONE VALENTINO BEURRE BOITE 100 G",103],["8410251004030","ROSEGONE AUX AMANDES MONTE TURIA PAQUET 140 G",51],["3279130109526","LUNE AUX NOIX FORTWENGER PAQUET 250 G",20],["3279130920572","ROND DE LUNE FORTWENGER PAQUET 250 G",23],["8413385019710","PALMIER FEUILLETE BQE 250 G",65],["8412997000666","MADELEINE ARENAS PAQUET 475 G",257],["3580280804101","AROME DE ROSE BOUTEILLE 50CL FANTASIA",5],["3580281325155","HARICOT COCO ROSE NON UE GRAIN DE FRAIS PAQUET 1KG",15],["3580281330159","LENTILLE BLONDE GRAIN DE FRAIS PAQUET 1 KG",98],["3580281330555","LENTILLE CORAIL NON UE GRAIN DE FRAIS PAQUET 1KG",158],["8003250001096","HUILE OLIVE VIERGE EXTRA ITALIE BTL 75 CL",29],["8423329114425","HUILE D OLIVE VIERGE EXTRA PEDRIZA BTL 75CL",166],["3142952505015","CHAIR TOMATE DE PROVENCE L.MARTIN BOITE 400 G",308],["8410313315814","HARICOT BLANC CIDACOS POT 400 G",95],["8715035110106","SAUCE SOJA KIKKOMAN BOUTEILLE 150 ML",86],["6921555509326","NOUILLE INSTANTANEE SAVEUR BOEUF JML 75G",4],["8853662001043","PATE CURRY JAUNE EXOTIC FOOD POT 200 G",28],["3580283045365","POIVRIERE POIVRE NOIR MOULU BEDROS 18G",4],["2600964000009","NOUGAT DE MONTELIMAR VRAC",2],["2608101000004","BONBON HARIBO CROCODILES HARY VRAC",4],["2608128000001","BONBON VIDAL MINI PICA FRAISE VRAC",2],["2608139000007","BONBON TROLLI DENT DRACULA VRAC",3],["2609821000008","OLIVE VERTE CASSEES FENOUIL VRAC",8],["2601458000000","FRUIT CONFIT MELON TRANCHE VRAC",1],["2609828000001","OLIVE SAUCE HERBES PROVENCE VRAC",29],["2609810000002","OLIVE CUISINEE CASSEE AIL VRAC",19],["3241960500309","NOIX COQUE GRENOBLE PAQUET 500G",93],["8009149600005","FARINE DE MAÏS FIORETTO PAQUET 1KG",11],["3302950102023","SAUCE BEARNAISE BOCAL 90 GR",47],["8717278750286","OIGNON FRIT POT 100G",63],["3162050045992","POIVRIERE SEL FIN 40G",5],["3580281070055","BOULGOUR FIN GRAIN DE FRAIS PAQUET 1 KG",12],["2600140000007","NOISETTE DECORTIQUEE",33],["2600147000000","CONFINADE DE TOMATES VRAC",29],["2600159000005","NOIX DE CAJOU GRILLEE SALEE VRAC",30],["2608102000003","BONBON KARANEIGE VRAC",5],["2601006000001","PANACHE SPECIAL TOAST (TAPENADE, CONF DE TOMATE)",62],["2608180000001","RECETTE MARINADES ANCHOIS PROVENCALE STAND",0],["2600201000007","RECETTE AIL APERITIF AUX HERBES DE PROVENCE",25],["2600200000008","RECETTE AIL APERITIF AUX PIMENTS",15],["2600901000000","BONBONS VRAC STAND + 1 KG",89],["2609843000000","NOIX COQUE FRANCE +500 GR",29],["3580280775364","CONFITURE MIRABELLE DE LORRAINE PTITES TARTI 315G",20],["2600292000009","MELANGE VITALITE VRAC",16],["8410223872995","TOURON CROCANTI/CARAMELO/AL PUNTO DE SAL 75GR",229],["3760122100107","FLEUR DE SEL AU PIMENT D'ESPELETTE 70G",9],["3580282816621","CHAMPIGNONS NOIRS SECHES EMINCES 80G CHAO AN",12],["3580281471005","RIZ LONG PARFUME NON UE 22.70 KG CHAO AN",12],["3580282816508","GINGEMBRE DESHYDRATE CRISTALLISE CHAO'AN 125G",28],["3580281325735","HARICOT OEIL NOIR NON UE PQT 500GR",3],["3580282816201","LAIT DE COCO 400 ML CHAO AN",121],["2600303000004","MELANGE CARAÏBES VRAC",3],["3580281280089","AMANDE EFFILEE 100G SACH1RECETTE B&S CUISINE",53],["3580281280140","AMANDE POUDRE 125G SACH1RECETTE B&S CUISINE",51],["3580281280508","NOISETTE DECORTIQUEE 125G SACH1RECETTE B&S CUISINE",40],["3580281282502","CERNEAUX NOIX INVALIDE MONO-USAGE 50G B&S CUISINE",1],["3580281210307","AMANDE EFFILEE 400G B&S CUISINE",37],["3580283511402","BOISSON COCKTAIL VIRGIN MOJITO 1 L",28],["3580283511426","BOISSON LITCHI GOYAVE 1 L",33],["3580283511600","NECTAR DE MANGUE BTL VERRE 1L",35],["3580283511617","NECTAR DE GOYAVE 1 LITREGOY",19],["3580281219041","BAIES DE GOJI 150G B&S BIEN&BON",6],["2608233000002","HARIBO VRAC TAGADA FRAISE",4],["3760010611531","PALETS DE CHOCOLAT LAIT DESSERT 200 GR",42],["0703170714653","PATE ITL 500GR CASA MILO 113 TRECCE DELL ORTO",27],["3269210254017","VIN ROSÉ AOP BIO CÔTES DE PROVENCE \"SOLÉANE\" 75CL",14],["3580281238721","CERNEAUX INVALIDES FRANCE 250G B&S CUISINE",34],["2609801000004","OLIVE DENOYAUTE MEDITERRANEENNE SEAU 9KG",41],["3760089260029","VIN ROUGE AOP CHIROUBLES \"SAVOYE\" 75CL",14],["3580283512508","PJ DE POMME BIO 20CL X 6",21],["2600221000001","AMANDE GRILLEE GOUT FUME VRAC",0],["3580281265925","PRUNEAUX D'AGEN MI-CUIT 250 GR",2],["8412554000535","DEMI LUNE DATTES AUX NOIX 250GRS",17],["3580281250167","PIGNON 200G B&S CUISINE",10],["3580281470046","RIZ PARFUME NON UE SAC 5 KG CHAO'AN",74],["2600225000007","FRUIT DE MER PRALINE 30% ALVEOLE",1],["3580282350095","FILET MAQUEREAUX CITRON ESTRAGON 176GR",112],["3580281920039","HUILE DE SESAME VIERGE 25CL",41],["3580282380924","THON MIETTE TOMATE 1/5",51],["8002331006234","PANETTONE RAISINS POMME CANNELLE",35],["3580280860473","RAVIER DE FRUITS 150GR",49],["2600228000004","MELANGE APERITIF SALE VRAC",17],["3580282370666","THON ENTIER HUILE 1/5 PECHE & FROID",53],["8032542743215","RIZ NERONE PQT 500GR",28],["3580283213306","GAUFRETTES APERITIVES MAROILLES GRATINES 50GR",27],["3336770007725","SIROP DE PECHE 70 C L",19],["3336770007695","SIROP D'ORGEAT 70 C L",8],["3336770007664","SIROP DE CITRON JINOT 70 CL",15],["3580283511549","CITRONNADE CITRON - CITRON VERT 1 L",14],["3580283048601","POIVRE VERT DE MADAGASCAR 110GR",12],["3258831001841","SAUCE VINAIGRETTE ECHALOTE MR RECORBET 350ML",8],["3700271980083","VIN BLANC AOP BOURGOGNE CHARDONNAY 75 CL",31],["3580281320068","HARICOT MUNGO BIO GRAIN DE FRAIS BIO 500G",4],["2600271000006","DUO GOURMAND VRAC",18],["3380380078767","GOMASIO BIO IDENAT POT 250GR",4],["8002331008603","PANETTONE TRADITIONNEL TISSU ROUGE 1KG",7],["3155700004944","HUILE D AVOCAT VIERGE 25CL",12],["3580282266037","SOUPE LENTILLES AU CURRY ET LAIT COCO BIO BTL 74CL",1],["3580281770443","SAUCE FOND DE VOLAILLE BEDROS 110G",10],["8020542110915","JUS CITRON VERT LIMMI 2X125ML",4],["0000030028203","LEVURE BOULANGERIE SECHE INSTANTANEE 125GR",17],["3185200000849","CROUTONS GOUT FROMAGE 75 GR",103],["8002331002595","PANETTONE BOITE CROUTE AMANDE ET SUCRE 1KG",29],["3580281841037","MELANGE 5 PARFUMS POT PET 80 GR BÉDROS",8],["3580281450062","RIZ CAMARGUE IGP BIO DUO DEMI-COMPLET/ROUGE 500 GR",28],["3580281230046","BANANES CHIPS BIO DOYPACK 70 GR B&S",11],["3580280775593","CONFITURE ALLEGEE BIO FRAISE 255 GR",25],["3580281232705","MELANGE VITALITE DOYPACK BIEN ET BON 200 GR",13],["3580280710716","PRALINE ROUGE CONCASSEE 12 % AMANDE 500 GR",20],["8002590017514","CRACKERS ROMARIN 250 GR",71],["8020542116016","JUS CITRON BIO LIMMI BOUTEILLE 250 ML",18],["3162050003077","GOUSSES DE VANILLE POUDRE 3 GR",33],["3760088861661","VIN ROUGE AOC VINSOBRES AMBRE 75 CL",45],["3463310025243","VIN BLANC AOC MENETOU SALON DOMAINE JESMET 75 CL",9],["3580281186190","PATES AMORINI N° 190 SAVINO PASTA 500 GR",30],["3162050015049","COLORANTS ALIMENTAIRES SAINTE LUCIE 3X10 ML",2],["3580281186756","PATES LANGUE D'OISEAU PETIT SAVINO PASTA 500 GR",59],["3580281186770","PATES SAVINO PASTA 500 GR",111],["3580281186695","PATES DITALINI LISCI N 69 SAVINO PASTA 500 GR",151],["3580281186244","PATES TORTIGLIONI N°24 SAVINO PASTA 500 GR",68],["6921555506035","NOUILLE INSTANTANEE SAVEUR POULET CHAMPIGNON 109 G",75],["3580283511297","PUR JUS DE POMME TROUBLE ORIGINE FRANCE 1 LITRE",69],["8423329002159","OLIVES RONDELLES VERTES PEDRIZA 170 GR",40],["3273191233022","BIERE AMBREE GAMBIERE LA CHOULETTE 33 CL",37],["3580283213344","GAUFRETTES APERITIVES OIGNON ET CHEDDAR 50 GR",12],["3580282260172","CHAMPIGNONS PIEDS ET MORCEAUX FRANCE 230 GR",36],["3580281040430","COUSCOUS COMPLET GRAIN DE FRAIS BIO 500 GR",29],["3558370001150","CHATAIGNES ENTIERES CUITES BIO BOCAL 210 GR",2],["3580282930372","TORTILLA WRAP 8X25CM CAMARILLO 490 GR",85],["3580282211099","DUO HARICOTS VERTS ET HARICOTS BEURRE 280G",22],["3580282217107","MINI FONDS D'ARTICHAUTS BOCAL 110 GR",27],["3580282205319","ASPERGE VERTE MINIATURE PEROU 100G",44],["8007080101865","MINI BRUSCHETTA APERITIVE ROMARIN 150 GR",41],["3580282213246","SALSIFIS FRANCE 395G",31],["3580281030554","MELANGE A L'ORIENTALE BIO 400 GR",2],["3580283215911","ONION RINGS 60 GR",21],["3580283512515","JUS DE TOMATE DE FRANCE BIO 4*20 CL",15],["3760010135730","BIERE IPA BIO \"ARMEN\" 33 CL",27],["3142952550015","SAUCE PIZZA LOUIS MARTIN BOITE 400 GR",64],["8410261151007","SANGRIA BOISSON A BASE DE VIN ROUGE DOM SIMON 75CL",4],["3263820001603","LENTILLE VERTE DE FRANCE BIO ETUI 500 GR",20],["3580280775166","CONFITURE ORANGE PAIN D'EPICE 265 GR",12],["3760009532434","BIERE AMERICAIN PALE ALE BIO \"NONNE\" 75CL",1],["2600248000008","ROCHERS 35G LAIT PRALINE NOISETTES VRAC",4],["8853662001050","PATE CURRY VERTE EXOTIC FOOD 220 G",22],["3580280530147","TISANE BIO POUR LA NUIT 20 SACHETS",19],["3580280530185","ROOIBOS BIO 20 SACHETS",15],["3580282110927","TOMATE ENTIERE PELEE SAVINO BOITE 480G",51],["3580288082280","BISCUITS CROQUANTS OLIVES ET ORIGAN 100 GR",16],["3580282110293","CHAIR TOMATE NATURE BIO SAVINO BOCAL 400 G",28],["3580281899403","NOIX DE MUSCADE ENTIERE FLACON BEDROS 18 G",17],["3580281899755","QUATRE EPICES POT BEDROS 80 G",35],["3580288080392","THON HUILE D'OLIVE EXTRA VIERGE BOC VERRE 130 GR",71],["3198129909643","COCKTAIL EFFERVESCENT SPRITZ NECT'ART 75 CL",2],["3580281898703","GRAINES DE MOUTARDE BEDROS FLACON 60 G",3],["3580288084390","GINGEMBRE MOULU BEDROS POT 65 GR",15],["3580288084437","MELANGE GRILLADES POT PET 75 GR BÉDROS",9],["3580288084444","KEUFTA MÉLANGE D'ÉPICES POT PET 83 GR BÉDROS",11],["3580288086172","ARACHIDE AROMATISEE AIL / FINES HERB. 300 GR B&S",6],["3662312022308","VIN ROUGE SAINT-EMILION AOC \"LÉO DE LA GAFFELIÈRE",18],["3259357320003","VIN RGE BERGERAC AOP \"RÉSERVE DES MILLAUDES\" 75 CL",12],["4792038700965","RENUTE THE VERT CITRON 20 PYRAMIDES 32G",25],["3558370001464","CREME DE MARRONS POT 500 GR",62],["3580288087018","MORILLES SECHEES BOCAL 30G IMPORT",76],["3573470510159","BIERE BRASSIN HIVER FRENCHY HOP 75CL",3],["3299514161018","POULET BASQUAISE BOCAL 300 G",12],["8005110005381","DOUBLE CONCENTRE DE TOMATE MUTTI 140 GR",111],["3580288089005","PUREE POMME BIO SSA 680 G",48],["2600997000007","OLIVES LECCINO ENTIERES VRAC",1],["3217690061564","SIROP DE SUCRE DE CANNE 70CL",8],["3700749309477","GINGER BEER BIO 33 CL",88],["3347431500356","FARINE DE SARRASIN BIO 500GR MOULIN DES MOINES",9],["3580288090025","BOISSON AVOINE 1L",93],["3580288090452","TISANE DETOX BIO 20 SACHETS",17],["5425001016907","FIGURINE CHOCO BONHOMME NEIGE 75GR",10],["3338591000961","VIN BLANC AOP MACON VILLAGES LUGNY 75CL",221],["3760301340416","VIN BLANC AOP PICPOUL DE PINET TICKET 75CL",16],["3580288092258","VELOUTE DE POTIRON 2X30CL",25],["3580288092531","GAUFRETTES TRUFFE D'ÉTÉ ET COMTE 50G",13],["3580288092968","CAFE 100% ARABICA GRAINS 1KG",47],["3580288092982","CAFE ETHIOPIE MOULU 250G",11],["2609851000009","DATTE MEDJOUL MAROC EXTRA LARGE +500 GR",52],["3580288093989","PERSILLADE BEDROS FLACON 40G",17],["3580288095969","MELANGE CHIMICHURRI POT 65 GR BEDROS",5],["3514123132915","VIN ROSE AOP LANGUEDOC COTES DES ROSES 75CL",1],["3580288096225","BOISSON THE MANGUE 1LM",32],["8018370013638","RISOTTO AUX 4 FROMAGES NATURALMENTE 250 GR",7],["2600337000001","MARINADE DE LEGUMES GRILLES",0],["3580288096447","SAUCE TOMATE RICOTTA SAVINO 190G",14],["3580288095716","SAUCE BOLOGNAISE 350G",23],["3580288096683","SUMAC BEDROS FLACON 38GR",12],["3580288094801","CORIANDRE POUDRE BEDROS FLACON 30G",11],["2609964000002","PALIER CERNEAU DE NOIX US + 300 GR",243],["3580288097345","POIS CHICHE GS BARBECUE 350 GR",15],["3580288097369","POIS CHICHE GS PEPPER LEMON 350 GRSA",24],["3701265004846","TABLETTE GOURMANDE LAIT CRUNCHY 90G",24],["2600984000003","PISTACHE GRILLEE SANS SEL",3],["3580288098182","SEL ROSE HIMALAYA MOULIN 110GR BÉDROS",31],["3580288098410","CURRY MOULU BEDROS POT 85G",52],["3580288098557","SOUPE DE POISSON 50CL",59],["3580288098533","VELOUTE DE GIROLLES 73CL",20],["3580288094832","FLACONS 37GR ANIS VERT BEDROS",13],["3760085610224","IGP VIN BLANC COTES.GASCOGNE UBY TORTUE SEC 75CL",35],["3580288101455","TARTELETTE CITRON 125G",17],["8006233101745","BELLINI CANELLA 75 CL",9],["3279130924631","SACHET MINI LAPIN CHOC LAIT PETILLANT 150 GR",5],["3770013130649","KEFIR BIO GINGEMBRE AGRUME 75CL",36],["3580288102926","SAUCE TERIYAKI 380GR",7],["3580288102872","AMANDE GRILLEE SANS SEL 100GR APERO&CO",21],["3580288102896","NOIX CAJOU GRILLEE SANS SEL 100 GR APERO&CO",17],["3580288103022","INFUSION POMME CANNELLE 20 PYRAMIDES 32G",23],["3580288099806","CREPES DENTELLES 120G",28],["2600424000006","NOIX DE CAJOU CARAMELISEE COCO VRAC",1],["3580288100342","BISCUIT COEUR FIGUE 165GR",29],["3580288099011","EAU FRUITEE TROPICAL 1,5L",11],["2600268000002","AMANDES ENROBEES CARAMEL",5],["3577060101642","POP CORN MICRO ONDABLE SALE 3X80G",46],["3580288101110","POIVRE VOATSIPERIFERY MOULIN BEDROS 45GR",6],["2600347000008","GUIMAUVE CRICK CHOCOLAT NOIR 5 KG",7],["2600348000007","GUIMAUVE CRICK CHOCOLAT LAIT 5 KG",19],["3580288103442","INFUSION VERVEINE 20 SACHETS",20],["3580288103633","BOISSON FERMENTE BIO ANANAS MANGUE 33 CL",5],["2600353000009","NOIX CAJOU GS AROMATISEE PARMESAN",27],["3580288103206","CAVIAR D'AUBERGINE APERO&CO 115GR",10],["3527904430681","SAUCE TARTUFATA 185 GR",8],["3397859658511","VIN RGE BIO AOP BORDEAUX CHT HERITAGE CAMARA 75CL",7],["2600437000000","PRUNEAU DENOYAUTE 44/55",6],["8684568302398","TABLETTE CHOCOLAT DUBAI 65G",12],["8720701513488","SACHET PETITE MAISON CHOC LAIT 150G",22],["3580281330852","LENTILLE VERTE FRANCE GRAIN DE FRAIS PAQUET 1 KG",42],["4712928344673","MINI MOCHI MANGUE 80G",9],["3527904430711","HOUMOUS A LA TRUFFE 100GR",5],["3580288105156","CAFÉ 50 CAPSULES ALU TACANA INTENSE 275GR",16],["3580288105316","SEL DE CAMARGUE IGP MOULIN 105 GR BEDROS",24],["3580288105675","PATES COQUILLETTE BIO SAVINO PASTA 500GR",57],["3580288105637","PATES PENNE RIGATE BIO SAVINO PASTA 500GR",39],["3481291032845","TRUFFES FANTAISIES CARAMEL COCOA BOX 200G",12],["3302950003733","SAUCE COCKTAIL BOCAL 90 GR",13],["8034125103287","MARRONS ENTIERS A CUISINER 420 GR",93],["3275179133485","SACHET PALET LAIT ET NOIR 150G",11],["3700961326696","CUILLIERE CHOCOLAT CHAUD SMARTIES 28G",49],["3257698115104","VIN BLANC IGP OC VIOGNIER MOULIN DE GASSAC 75CL",322],["3364610079885","VIN BLANC SAUTERNES COMTE DE BEAULIEU 75CL",4],["3514123139341","VIN ROUGE AOP CORBIERES DE GEORGES 75CL",6],["2600442000002","ARACHIDE KRIKRI VRAC",4],["3580288109277","COUSCOUS AUX EPICES GDF 400G",16],["3701419701966","BIERE AMBREE 7.5° PACK 6*25CL",18],["3463640085290","AOC HC NUITS ROUGE MAIZIERE 75CL",8],["8429583023602","SARDINES A L'HUILE DE TOURNESOL PNE 85G MAROC",149],["3330720660602","CONFIT D'OIGNONS 100 GR",31],["3580288115124","PFA 2026 - 13 CASES PAUSE CAFE 350 GR",5],["3580288107570","MELANGE CEVICHE SACHET DECOUVERTE 16GR BEDROS",13],["3701342303855","PATE A TARTINER PRALINEE 200G",4],["3580288107655","MAIS GRILLE MOUTARDE MIEL 400GR",26],["2600756000002","BANANES CHIPS DESHYDRATEES VRAC",10],["2609048000003","RECETTE TRIO GRILLE SANS SEL",3],["3580288104715","TOMATE SECHEE A L'HUILE 200GR",39],["2600355000007","ABRICOT SEC DE FERGHANA",0],["3580288108188","CAPPUCCINO 200G",7],["3580288108256","CHAI LATTE 170G",23],["3580288108430","PULPE DE TOMATE EN DES AU BASILIC SAVINO 400G",101],["3580288108867","TABLETTE 100G CHOC NOIR 57% FRAMBOISE",67],["3580288108881","TAB CHOC NOIR AMANDES NOISETTES RAISINS 200G",19],["3580288109635","TAB CHOC BLANC COCO 200G MAISON MONTFEVE",15],["3580288109666","TAB CHOC NOIR TRUFFE 150G MAISON MONTFEVE",15],["8718144573817","OIGNONS FRITS GOUT BACON 100 GR",4],["3580288108386","SAUCE BARBECUE 370GR",26],["3580288109741","PUR JUS ANANAS COSTA RICA BTL 1L",57],["3580288109802","HUILE DE NOISETTE FINE 25CL",19],["3580288110198","LIMONADE BIO 33CL",22],["3580288110730","FEVES GS APERO&CO 500G",22],["3580288110617","TAB CHOC NOIR CORSE PATISSIER MAISON MONTFEVE 200G",116],["2600356000006","RECETTE TRIO OLIVES FARCIES",9],["3580288106467","PUR JUS CLEMENTINE PET 1L",21],["8938507849131","EAU DE COCO 1L",281],["3580288108003","HUILE D'OLIVE EXTRA BIOLOGIQUE 750ML",25],["3580288109413","SAUCE CURRY MANGO SQUEEZER 340GR",11],["6194000210058","HARISSA TUBE 70G TUCAL TUNISIE",44],["6194000210027","HARISSA BOITE 135G TUCAL TUNISIE",27],["3271916976759","BIERE BLANCHE JENLAIN 75CL",13],["3580288111263","BOISSON DEFENSE 1L VERRE",6],["3580288111447","PROSECCO BRUT DOC CASA VELLARO 75CL",581],["2600421000009","MELANGE OSAKA VRAC",57],["3580288111799","ANTIPASTI ARTICHAUTS GRILLES 190GR",11],["3770031961478","CHICOREE CARAMEL CHERICO 120G",3],["2609725000005","OLIVES A L'ITALIENNE VRAC",0],["3580280710051","ARACHIDE CARAMELISEE PAQUET 500 G",8],["8412342000198","MADELEINE SANTA CRUZ BOITE 720 G",59],["3580281545072","POIS CHICHES GRILLES LEBLEBIS BLANCS 500GR",22],["3580281040355","COUSCOUS MOYEN GRAIN DE FRAIS PAQUET 1 KG",28],["3580281042052","SEMOULE EXTRA FINE GRAIN DE FRAIS PAQUET 1KG",60],["3760150332099","CROZET NATURE SAVEURS DES ALPES BOITE 400 G",30],["3580281210246","AMANDE DECORTIQUEE 400G B&S CUISINE",97],["3580281270035","RAISIN BLOND JUMBO 500 GR B&S CUISINE",38],["3580281270141","RAISIN THOMPSON JUMBO PAQUET 500 G",3],["8020542110212","JUS CITRON LIMMI 2X125ML",31],["3580281760093","HARISSA BERBERE FANTASIA POT 190 G",11],["3580281822029","CURCUMA MOULU BEDROS COUSSIN 250G",14],["3580281893227","POIVRE NOIR MOULU BEDROS COUSSIN 250G",8],["3142952505213","CHAIR TOMATE HERBES PROVENCE L.MARTIN BOITE 400 G",35],["8715035210301","SAUCE TERIYAKI KIKKOMAN BOUTEILLE 250 ML",17],["3580283511334","BOISSON CRANBERRY BOUTEILLE 75 CL",67],["8853662040172","SAUCE NUOC MAM EXOTIC FOOD BOUTEILLE 250ML",20],["8710502179020","COOKIE TRIPLE CHOCOLAT PQT 200G",16],["2608109000006","BONBON TAGADA PINK VRAC",0],["2608113000009","BONBON HARIBO CARENSAC VRAC",12],["2608114000008","BONBON HARIBO DRAGIBUS VRAC",3],["2608119000003","BONBON HARIBO FLOPPY VRAC",1],["2608317000003","BONBON OEUFS VRAC",0],["2608316000004","BONBON CERISES VRAC",0],["2600286000008","OEUF CHOCOLAT LAIT PRALINE VRAC",1],["2609835000001","OLIVE NOIRE COQUILLOS VRAC",14],["2601463000002","FRUIT CONFIT ORANGE TRANCHE VRAC",16],["2601481000008","LAMELLE ECORCE ORANGE FRUITS CONFITS",30],["2600111000005","AMANDE COQUE VRAC",0],["2600169000002","FRUIT DESHYDRATE ALOE VERA MORCEAUX VRAC",0],["2600103000006","MELON LAMELLE DESHYDRATE VRAC",2],["2600432000005","PAPAYE LAMELLE DESHYDRATEE VRAC",4],["2600150000004","AMANDE GRILLEE SALEE VRAC",13],["8410791298616","OLIVE FARCIE PATE ANCHOIS BOITE LOT 3X50G",6],["3025051590116","OLIVE FARCIE AMANDE SAVINO BOCAL 125G",2],["3302950102047","SAUCE BOURGUIGNONE 90 GR",30],["3305044020395","SEL FLEUR DE SEL DE GUERANDE POT 125G",37],["6194055500135","DOUBLE CONCENTRE TOMATE BTE 4/4 800G",61],["3760093910187","BARBE A PAPA LOT DE 3X25G",23],["3529820860009","BISCUIT LONGUETTE BQE 200G",39],["3580281580042","PISTACHES GRILLEE SALEE 400G B&S L'APERITIF",18],["2600131000009","DATTE MEDJOUL ISRAEL VRAC",40],["2600203000005","NOIX DE CAJOU NATURELLE VRAC",41],["2600328000003","BAIE DE GOJI VRAC",16],["2600803000009","MELANGE TOKYO VRAC",27],["2609826000003","OLIVE VERTE FARCIE AMANDE VRAC",56],["2608144000009","TROLLI POULPY VRAC",1],["2609842000001","ABRICOT SEC MALATYA +500 GR",7],["2609882000009","PALIER AMANDE GS + 400 GR",15],["3580280775302","CONFITURE ORANGE CORSE CLEMENTINE P'TITES TAR 315G",44],["3580283512256","PUR JUS DOUCEUR DE FRUITS BTL VERRE 1L",22],["4008615718743","BOUCHEES DE STOLLEN AUX POMMES 300 GR",40],["3065620027070","PATE OEUFS 707 NIDS 7MM FR 250G BELLE ALSAC",12],["3580284315122","PITA SACHET 400 GR COMPTOIR CARTHAGE",35],["2600302000005","AMANDE SUCREE SESAME VRAC",7],["2600219000006","RECETTE MARINADES POIVRON FARCI THON VRAC/STAND",0],["3580281280522","NOISETTE EMONDEE DOYPACK 1 RECETTE 125 GR B/S",35],["3580281020081","GALETTES DE RIZ BIO 100G",25],["2600688000002","MELANGE SPORTIF VRAC",19],["3580288083461","AMANDE DECORTIQUEE 800G B&S CUISINE",707],["3330720661029","DELICE DE FOIE GRAS DE CANARD AU VIN BLANC 100GR",25],["3580281770412","ROUILLE BOCAL 90 GR",207],["8017070361384","PATE ITL 500GR CASA MILO 138 ARCOBALENO",5],["3700271944122","VIN ROUGE AOP BOURGOGNE PINOT NOIR 75CL",13],["3258831001827","SAUCE VINAIGRETTE H.OLIVE / TOMATES SECHEES 350 ML",13],["3580280775241","PATE A TARTINER BIO 350GR",37],["3298020519030","VIN ROUGE AOP FITOU \"PRESTIGE\" 75CL",25],["3261570005414","BIERE BLONDE LA DIVINE PACK 6*25CL",65],["3580281325346","HARICOT FLAGEOLET VERT FRANCE PQT 500 GR",3],["8002331006135","PANETTONCINO 100 GRS",110],["2609908000006","OLIVE DENOCCIOLATE CAPRICCIOSE VRAC",49],["3267110000994","PUREE DE SESAME BLANCHE BIO 280G",30],["3507110013953","VIN ROSÉ AOC CABERNET ANJOU \"AMBROISIE\" 75CL",36],["2609916000005","PALIER SPECIALITE DE PRUNEAUX 28/33 + 500GR",25],["3580281217009","MURE BLANCHE BIEN&BON 150 GR B/S",11],["3580281230886","CRANBERRIES ENTIERES BIEN&BON B/S 200 GR",2],["3580280775449","CONFITURE DE FRAMBOISES WILLIAMETTE 315G",28],["3088541000281","MIEL ACACIA 375G",17],["3580281725085","OIGNONS BLANCS GUSTADEA POT 228 ML",21],["3336770067736","SIROP DE FLEUR DE SUREAU 70 CL",14],["3378261100331","VIN ROSÉ IGP MÉDITERRANÉE \"HARÈS\" 75 CL",25],["2609933000002","PALIER MELANGE VITALITE + 500 GR",13],["2600433000004","FIGUE SECHEE GRANILLO BLANCHE",23],["3340778002392","VIN ROUGE AOP BOURGOGNE HAUTES-CÔTES DE BEAUNE 75",15],["3580282265320","SOUPE HARIRA BTL 74CL",16],["3546270000502","VIN BLANC IGP GARD SAUVIGNON LES VIGNERONS BIB 3L",7],["3198129880195","VIN ROUGE AOP CÔTES DU RHÔNE \"GRANVILLON\" BIB 3L",23],["5410383100009","PAIN EPICES BIO TOAST POIVRE SEL GUERANDE 150 GR",36],["3580281080115","MUESLI CROUSTILLANT NOIX 450 GR",76],["3580281238790","CERNEAUX NOIX BIO 100 GR B/S",16],["3580281218037","BANANE SECHEE BS LA PAUSE 250 GR",27],["3580280530048","TISANE BIO POUR LA NUIT 20 SACHETS",19],["2600264000006","PRALINE ENTIERE ROUGE 12% AMANDE VRAC",2],["2609945000007","OLIVE DUO BELLA DI CERIGNOLA VRAC",17],["3580281230480","CUBE DE GINGEMBRE BIO 110 GR",8],["3580281080160","FLOCON D'AVOINE BIO 500 GR",145],["3580283213337","GAUFRETTES CHORIZO MOZZARELLA 50GR",26],["3760020820718","TUILES SALEES 170 GR",20],["3580282930280","CAMARILLO SAUCE GUACAMOLE 300 GR",5],["3185200018011","CROUTON AIL SACHET 75 GR",375],["3770004616510","BIERE HOPFLOD TRIPLE 75CL",8],["3770004616480","BIERE HOPFLOD BLONDE 75 CL",9],["3416140121944","CLAIRETTE DE DIE AOC DOUX BIO \"TRADITION\" 75 CL",3],["3580282350118","FILET MAQUEREAUX SAUCE ESCABECHE 169 GR",79],["3273191233039","BIERE BLANCHE GAMBIERE LA CHOULETTE 33 CL",50],["3580281825044","RAZ EL HANOUT ROUGE COUSSIN 250 GR BEDROS",8],["3580282264972","VELOUTE DE POTIRON ET PATATE DOUCE BIO 73CL",27],["3580281360422","POLINTE INSTANTANEE GRAIN DE FRAIS 500 GR",104],["2600735000009","NOIX CAJOU THYM ROMARIN GS AROMATISE VRAC",30],["3580282211013","HARICOTS VERTS ENTIERS EXTRA FIN KENYA 345 GR",336],["3038359010569","SEMOULE FINE LE RENARD 2 KG",30],["3580282135166","PUREE DE TOMATES BIO BOUTEILLE 700 GR",46],["3580282280002","MAIS CROQUANT FRANCE LOT DE 3 X 140 GR",80],["5430000538817","BANANE SECHEE BIO 125 GR",3],["5430000538800","ANANAS SECHE BIO 125 GR",2],["8002333007536","GRESSIN STIRATINI AU SESAME 250 GR",20],["3256860700087","EAU MINERALE NATURELLE PETILLANTE 1L",13],["3364610062054","VIN ROUGE CÔTES BOURG AOC \"CHÂTEAU LESTRILLE\" 75CL",23],["3198129905409","VIN BL C. DE GASCOGNE IGP \"LES JOLIS CÉPAGES 75 CL",9],["2601484000005","LAMELLE ECORCE CITRON FRUITS CONFITS",12],["3580288082945","POIVRE BLANC GRAINS MOULIN BEDROS 54G",6],["3580288080415","FILETS DE THON HUILE OLIVE & TOMATES SECHEES 130 G",11],["3162050024027","LEVURE BOULANGERE STE LUCIE 5 SACHETS",41],["3198129909834","BOISSON A BASE DE VIN ROSE PAMPLEMOUSSE 75 CL",2],["3580288084253","5 BAIES BEDROS MOULIN 38 G",17],["3580288084260","AIL BLANC SEMOULE BEDROS POT 110 G",43],["3580288084307","GENIEVRE BAIES BEDROS FLACON 25 G",12],["3580288084826","HERBES DE PROVENCE LR POT BEDROS 32G",30],["3580288084840","MASSALE MELANGE D'EPICES BEDROS POT 67 G",13],["3580288084512","PAPRIKA FUME FLACON BEDROS 38 G",35],["8413178368810","MONSTER MIX 180 GR",3],["3359950415721","VIN ROUGE CÔTES-DU-RHÔNE AOC \"SAINT-ESPRIT\" DELAS",30],["3580288087292","CAFÉ 10 CAPSULES BIO ALU WALLAGE FRUITE 55GR",46],["3580288087278","CAFÉ 10 CAPSULES ALU PERLA LUNGO 55GR",51],["4792038700972","RENUTE THE VERT NATURE 20 PYRAMIDES 32G",16],["4792038700927","RENUTE THE NOIR AUX EPICES 20 PYRAMIDES 32G",26],["4792038700989","RENUTE THE VERT GINGEMBRE CITRON 32G",37],["3558370001471","CREME DE MARRONS D ARDECHE 250 GR",44],["3760045045172","WHISKY FRANÇAIS SINGLE MALT ARLETT 70 CL",5],["3336770067828","SIROP DE MYRTILLE 70 CL",9],["3700749309507","LEAMO BIO MATE 33 CL",24],["8411578500878","CITRON BELDI BOCAL 400 G",50],["3580288089982","8 PAINS AU CHOCOLAT 360GR",76],["3580288089661","MELANGE CHILI POT PET 73G BÉDROS",18],["3580288090032","BOISSON COCO 1L",46],["3580288090650","PATE LASAGNE SS OEUFS SAVINO 500G",22],["5201044011785","LOV - LE P'TIT ENCAS CHOCOLAT BANANE 70G",40],["3580288090063","SOJA CUISINE BIO 25CL",60],["3580288086950","MELANGE ESPAGNOL POUR PAELLA POT PET 86 GR BÉDROS",12],["8410525255168","SACHET CONES HALLOWEEN 67GR",31],["3352260293706","VIN ROUGE IGP PAYS D'OC FINE GUEULE 75CL",16],["3580288092920","CAFE PEROU BIO GRAINS 500G",8],["3043936010986","LAIT CONCENTRE SUCRE 300G",15],["4901002075484","PATE DE WASABI 43G",13],["3580288093866","CAGETTE 1.5KG NOIX COQUE GRENOBLE",19],["3580288094078","CHINOIS 600G",40],["3580288094290","SAUCE WORCESTER 150 ML",12],["3580288094238","10 PAINS AU LAIT PEPITES DE CHOCOLAT 350G",53],["3580288094733","PETIT EPEAUTRE DEC. GRAIN DE FRAIS BIO FRANCE 500G",12],["3580288094979","TORTILLA CHIPS NACHO CHEESE CAMARILLO 200G",19],["3580288094863","CURCUMA FLACON BEDROS 40 G",39],["3580281355039","POIS CHICHE GRAIN DE FRAIS BIO FRANCE 500G",13],["3580288095297","CURL CACAHUETE 90G",31],["3580288095624","HARICOTS ROUGES FRANCE 265G",43],["3580288095976","MELANGE BBQ POT 107 GR BEDROS",14],["3580288095723","SAUCE NAPOLITAINE 350G",14],["3580288097222","ARACHIDE ENROBEE SWEET CHILI DOYPACK 200 GR",26],["3580288096874","COEUR D'ARTICHAUT POT 175 GR",47],["3337739008296","RAVIOLI PUR BOEUF 650G",12],["3580288097352","POIS CHICHE GS CHILI LEMON 350 GRSA",41],["5425001019144","SUCETTE CHAUVE-SOURIS CHOCO LAIT 25G",11],["2600983000004","NOIX CAJOU GRILLEE SANS SEL",8],["3580288098434","PESTO RICOTTA NOIX 190G",27],["8002630106215","PANETTONE CHOCO RICO 500G",81],["8016017001840","VINAIGRE BALSAMIQUE IGP PREMIUM 25CL",6],["3580288094900","BADIANE ANIS ETOILEE POT 28GR BEDROS",27],["3532647915647","AOP VIN BLANC SANCERRE DOMAINE CHEZATTE 75CL",7],["3532646491579","AOP VIN ROUGE SANCERRE DOMAINE CHEZATTE 75CL",1],["3580288099028","MELANGE CHAMPIGNONS SYLVESTRES 30G",1],["3443050000083","AOC VIN BLANC MACON CHAINTRE DOM.PAQUET 75CL",9],["3580288101431","TARTELETTE CHOCOLAT MAISON DES DELICES 125G",22],["8714975011955","SUCRE EN GRAINS 350 GR",14],["8015312782539","SAUCE TOMATE CERISE 310 GR",39],["3580288101998","PENNE RIGATE CONTI 500 GR",111],["3580288101950","FARFALLE CONTI 500GR",83],["3580288102575","PATES PENNE 500 GR SAVINO PASTA N°920 CUISSON RAP",47],["2600745000006","RECETTE CHOCO DUO STAND",12],["3580288100724","DOYPACK RIZ A LA TOMATE 220G",9],["3580288102810","MELANGE TERRE FEU 150GR APERO&CO",7],["3580288102889","ARACHIDE GRILLEE SANS SEL 100GR APERO&CO",21],["8720701511989","SACHET GINGERBREADMAN CHOC LAIT 150G",31],["2600422000008","MELANGE LIBANAIS",1],["3580288099844","LENTILLE VERTE GRAIN DE F CUISSON RAPIDE 360 GR",46],["3580288100083","MELANGE LIBANAIS POT 75 GR BEDROS",22],["3580288100021","AUBERGINES A LA PROVENCALE LA CONSERV FAM 520G",14],["3580288099288","COLA ARTISANAL 75CL",44],["3580288100267","RAZ EL HANOUT BEDROS POT 75G",29],["3580288100656","SAUCE ANDALOUSE SQUEEZER 340GSAUCE",12],["3577060101666","POP CORN MICRO ONDABLE SUCRE 3X90G",48],["3580288101097","PIMENT CHIPOTLE BEDROS FLACON 45 GR",3],["3580288101202","MELANGE 3 BAIES MOULIN BEDROS 35GR",29],["3580288101011","BARRE CEREALE POMME VERTE 126G",10],["2609723000007","PALIER GUIMAUVE CRICK CHOCOLAT LAIT + 300 GR",21],["2609971000002","OLIVE VERTE FARCIE JALAPENO VRAC",11],["3580288103435","INFUSION THYM 20 SACHETS",29],["3580288103510","CONCENTRE A DILUER ORANGE CITRON",19],["3580288103602","TAPENADE NOIRE APERO&CO 115GR",46],["3580288103589","DELICE TOMATE ET CHEVRE APERO&CO 115GR",28],["3018270490183","BONBON MALLOW 300GR",11],["3580288104500","ECHALOTE FRANCE FLACON BEDROS 27 G",11],["2609968000008","OLIVE VERTE FARCIE TOMATE SECHEE VRAC",8],["3527904430704","CAVIAR D'AUBERGINE A LA TRUFFE 100GR",7],["3580288105491","MELANGE POTATOES POT 85GR BEDROS",18],["3580288105668","PATES FARFALLE BIO SAVINO PASTA 500GR",57],["3580288105651","PATES FUSILLI BIO SAVINO PASTA 500GR",46],["5901946202730","CORNICHONS AU SEL VORTUMNUS 390GR",40],["3340529963002","VIN ROUGE IGP PAYS D'OC GRENACHE TRACTEUR 75CL",7],["3580288105729","MELANGE ARRABIATA POT 60 GR BEDROS",8],["5410768001235","MINI MARSHMALLOWS 180G",42],["5411901092448","BOMBE CHOCOLAT CHAUD 40G",33],["3701260600036","BOISSON BIO JOMO THE BLANC PECHE HIBISCUS 35CL",24],["3580288106375","PATES SPAGHETTI COMPLET SAVINO PASTA 500 GR",69],["3580288106238","PINSA 230 G",1053],["3110846273210","PAPILLOTES NOIR ET LAIT 360G",19],["5411333141950","SACHET SAPIN CREME DE NOISETTES 150G",23],["3234780001361","CROZES HERMITAGE BLANC MONTS ET COLLINES 75CL",7],["2600438000009","NOIX DE CAJOU KRIKRI VRAC",3],["3580288113762","COLA ZERO ARTISANAL 75CL",22],["3332418011000","AOP VIN BLANC CHABLIS 1ER CRU COTE DE LECHET 75CL",4],["6194000240161","DOUBLE CONCENTRE DE TOMATE 800G TUCAL TUNISIE",18],["2608405000007","BONBON PECHE VRAC",0],["3517471161286","TRANCHE DE CAKE BANANA BREAD 80G",34],["3760045047091","GIN FRANCAIS EDENIA 70CL",1],["3425987309101","VIN BLANC SAVOIE AOC J'PEUX PAS J'AI RACLETTE 75CL",35],["3580288107020","SELECTION DE CHAMPIGNONS PNE 185 GR",13],["3580288107549","MELANGE YASSA SACHET DECOUVERTE 20GR",12],["3580288107600","KADAYIF GRILLE 200G",17],["8054040020070","PATE A TARTINER PISTACHE 200G",8],["3580288107693","LA BELLE CHIPS PAYSANNE BIO 125G",44],["6937891303870","NOUILLE INSTANTANEE BOL 127G SAV POULET TERIYAKI",37],["4901515359019","KIKKOMAN SOUPE MISO AKA INSTANTANEE 30G",8],["3580288108263","MATCHA LATTE 170G",11],["3580288109772","PAIN TRANCHE DEMI LUNE 500G",63],["3173284186245","TAB CHOC LAIT PRALINE 150G MAISON MONTFEVE",12],["3580288109673","TAB CHOC NOIR NOISETTE 200G MAISON MONTFEVE",44],["3580288109895","DATTES KHALAS BARARI 500GR",114],["3052011009210","MAYONNAISE EN TUBE 175GR",72],["3760224510460","VIN ROSÉ AOP CÔTES DE PROVENCE \" DOMAINE L'ALLAMAN",48],["3580288106498","JUS ORANGE PET 1L",55],["3576730495647","CAFE EXPRESSO INTENSE 54 DOSETTES",8],["3142951112016","DOUBLE CONCENTRE DE TOMATE 70G LOUIS MARTIN",28],["3580288109789","THYM 32GR POT BEDROS",15],["3760127536017","PUNCH AU RHUM ANANAS 30° LES ARRANGES 70CL",2],["2600435000002","POIS CHICHES SUCRE SESAME",9],["8413385019703","TORSADE FEUILLETEE BQE 200 G",42],["8410915102119","RIZ SPECIAL PAELLA PAQUET 1KG",6],["3580281040058","COUSCOUS FIN GRAIN DE FRAIS PAQUET 1 KG",29],["3580281330753","LENTILLE VERTE GRAIN DE FRAIS PAQUET 1 KG",142],["3580281340059","MAIS A ECLATER GRAIN DE FRAIS PAQUET 1 KG",23],["3563490010029","MOUTARDE FORTE POT 370 GR",133],["3580281862322","SESAME DOREE BEDROS COUSSIN 250G",18],["8410086520101","CARDON AU NATUREL EMPERATRIZ POT 400 G",14],["8715035360303","SAUCE YAKITORI KIKKOMAN BOUTEILLE 250 ML",22],["4901515349652","VINAIGRE POUR SUSHI BOUTEILLE 300ML",35],["6921555571668","NOUILLE INSTANTANEE SAVEUR PORC BOL 116 G",53],["8853662003023","SAUCE PIMENTEE SRIRACHA EXOTIC FOOD BTL 200ML",33],["8853662003078","SAUCE AIGRE DOUCE EXOTIC FOOD BOUTEILLE 200 ML",28],["3162050009062","LEVURE CHIMIQUE SAINTE LUCIE SACHET 5X10G",77],["3162050019597","VERMICELLE MULTICOLORE SAINTE LUCIE FLACON 70G",4],["3162050025314","PREPARATION NAPPAGE TARTE SAINTE LUCIE 5X10G",4],["8002333007895","GRISSINI CORTI SESAME PANEALBA SACHET 250G",50],["8002333007437","GRISSINI HUILE D'OLIVE PANEALBA PAQUET 125G",64],["3580283511358","BOISSON GRENADE BOUTEILLE 75 CL",44],["3580284311018","AIL APERITIF AU BASILIC SAVINO POT 228ML",8],["3561770003174","CREME DE CARAMEL AU BEURRE SALE 220 GR",8],["2600118000008","AMANDE CARAMELISEE VRAC",20],["2609836000000","OLIVE VERTE PICHOLINE MAROC VRAC",21],["2600967000006","ORANGETTE CHOCOLAT NOIR VRAC",7],["2601452000006","FRUIT CONFIT BIGARREAU TRICOLORE VRAC",8],["2601483000006","LAMELLE ECORCE ORANGE EPAISSE FRUITS CONFITS 5408",6],["2600129000004","MELANGE EXOTIQUE VRAC",19],["2600161000000","NOIX DE PECAN VRAC",21],["2609809000006","OLIVE PIMENTEE A LA MEXICAINE",11],["2609806000009","OLIVE CUISINEE ROMAINE VRAC",32],["2609804000001","OLIVE PIMENTEE AU CUMIN",6],["3580281223635","DATTES DEGLET NOUR RAVIER 500G B&S LA PAUSE",102],["3580281223628","DATTES DEGLET NOUR RAVIER 500G B&S LA PAUSE",169],["3760018560015","PUR JUS POMME BOUTEILLE 1L",183],["3580283510207","PUR JUS POMME FRAMBOISE BOUTEILLE 1L",6],["3580283511105","NECTAR PECHE JAUNE BOUTEILLE 1L",10],["3580283512218","PUR JUS MULTIFRUITS BTL VERRE 1L",147],["8011033016007","COUSCOUS FIN BACCHINI BOITE CARTON 500G",17],["8011033006008","COUSCOUS MOYEN BACCHINI BOITE CARTON 500G",69],["2600102000007","TOMATES SECHEES TUNISIE VRAC",16],["2600104000005","DATTE FOURREE VRAC",19],["2609839000007","OLIVE KALAMATA VRAC",19],["2609853000007","TAPENADINE VERTE VRAC",19],["2609854000006","TAPENADINE NOIRE VRAC",28],["2608181000000","RECETTE MARINADES FILET ANCHOIS ALL.MARRON STAND",1],["2609844000009","GOJI + 400 GR",15],["2609849000004","PALIER AMANDE DECORTIQUEE + DE 500 GR",168],["2609861000006","PALIER TOMATE SECHEE TUNISIE STAND +500 GR",0],["2609862000005","PALIER FIG. BAGLAMA N2 5 KG + DE 500 GR",0],["3580281715628","CORNICHONS EXTRA-FINS GUSTADEA POT 37CL",168],["3580282816102","POUSSES DE HARICOT MUNGO 180G CHAO AN",11],["3580281280126","AMANDE HACHEE DOYPACK 1 RECETTE 125 GR B/S",15],["3267110000543","PUREE D'AMANDE BLANCHE BIO 300G",8],["3173990058218","BISCUIT BIO EPEAUTRE SESAME ALBON 150G",46],["3580281282205","GRAINE COURGE DEC CRUE MONO-USAGE 70G B&S CUISINE",53],["3507570020133","PANNA COTTA 40 GR",34],["3580281210406","AMANDE POUDRE BLANCHE 400G B&S CUISINE",167],["5411333401610","BOITE LUXE PRALINES CARRES 258 GR",14],["8715035250307","KIKKOMAN SAUCE SOJA SUCREE 250ML",81],["3580281771242","BOUILLON DE LEGUMES BEDROS 80G",103],["3700271943026","VIN BLANC AOP BOURGOGNE ALIGOTÉ 75CL",42],["3198129275991","VIN ROUGE AOC RASTEAU \"LOUIS FONTAINE\" 75CL",33],["3221247353200","VIN BLANC ALSACE RIESLING AOC SEC \"JUX\" 75CL",31],["5410383585004","PAIN EPICES TOAST NOIX FIGUES 150GR",58],["8412554000382","DEMI LUNE FIGUES AUX AMANDES 250GRS",20],["3580283511389","JUS DE TOMATE DE PROVENCE 1 LITRE",25],["3580280775432","CONFITURE 4 FRUITS ROUGES 265GR PTITES TARTINES",17],["3245310084716","CERISE NOIRE AU PIMENT D'ESPELETTE 130GR",11],["3580282390039","THON NATUREL 1/2 PECHE ET FROID",43],["5410383012029","PAIN D'EPICES MIEL/FIGUES TRANCHE",38],["3580280860480","RAVIER DE LEGUMES 150GR",28],["2600307000000","NOIX DE MACADAMIA GRILLEE A SEC VRAC",0],["8023181002689","VIN ROUGE DOC CHIANTI ITALIE 75CL",19],["3336770007596","SIROP DE MENTHE VERTE 70 CLMEN",14],["3580281665244","OLIVE NOIRE DENOYAUTEE A LA GRECQUE SAVINO 195G",66],["2609913000008","OLIVE DENOYAUTEE BASILIC FRAIS",27],["2608253000006","SURFIZZ VRAC",3],["3580281320082","TRIO DE LENTILLES BIO GRAIN DE FRAIS BIO 500G",16],["8411547213259","EAU MINERALE SOLAN DE CABRAS PACK 6 X 33 CL",257],["3352260182802","VIN BLANC IGP PAYS D'OC \"PETITS VIGNERONS\" GRENACH",10],["3299151257518","VIN ROSÉ AOP CÔTES DE PROVENCE \" FLEUR\" 75CL",58],["3299152373217","VIN ROSÉ IGP VAR CÉPAGES GRIS LES CÉPAGES DU 75CL",55],["3580282816355","NOUILLE SECHE INSTANTANEE 400 G CHAO AN",204],["3380380085802","SARRASIN DECORTIQUE BIO IDENAT 500 GR",14],["3380380002182","PROTEINES DE SOJA GROS BIO IDENAT 150 GR",24],["8018945700086","BOISSON APERITIVO ITALIANO \"APERTI\" 70CL",23],["8711200382903","MAYONNAISE HELLMANN'S 404 GR",64],["3563490016908","MOUTARDE AU MIEL 220 GR",26],["5410383110190","PAIN EPICES BIO NATURE 25% MIEL 150 GR",116],["3580282266051","VELOUTE DE LEGUMES VARIES BIO BTL 74 CL",24],["2600706000007","MELANGE CANADIEN VRAC",14],["3088541002940","SIROP D'AGAVE BIO SQUEEZER 250 GR",44],["3580282297000","ABRICOT AU SIROP 400 GR",5],["3580282816188","LEGUME POUR WOK CHAO'AN 180G",11],["3580280744827","PETITS PAINS GRILLES SUEDOIS 225 GR",42],["3580281665602","OLIVES BIO VERTES DENOYAUTEES POT 160 GR",33],["3580281892053","MELANGE 5 BAIES BEDROS POT 70 GR",24],["3580281450048","RIZ DE CAMARGUE IGP BIO LONG BLANC 500 GR",66],["3580281080108","MUESLI CROUSTILLANT 2 CHOCOLATS 450 GR",138],["3580281219126","BAIE DE GOJI BIO DOYPACK B/S 100 GR",25],["3580281210000","AMANDE DECORTIQUEE BIO DOYPACK 125 GR B/S",26],["3580280530086","ROOIBOS BIO 20 SACHETS",3],["3352260191101","VIN ROUGE IGP BIO PAYS D'OC MERLOT \"BE BIO\" 75CL",8],["5412956214656","CHOCOLAT LAIT 31% 100 GR",38],["3580281280812","PRALINE CONCASSEE 12 % AMANDE DOYP.125 GR BS",14],["2609947000005","OLIVE VERTE NOCELLARA DEL BELICE VRAC",9],["3580281837139","MELANGE SPEC.GUACAMOLE POT PET 110 GR BÉDROS",18],["3760020820725","TUILES PAPRIKA 170 GR",22],["3198129882885","VIN ROUGE AOP BORDEAUX \"LOUIS LÉON\" BIB 3L",7],["3760043172320","VIN ROUGE BIO PIC ST LOUP BOIS ST JEAN 75 CL",33],["3580283512492","PUR JUS ORANGE BIO AVEC PULPE 75 CL",36],["2600713000007","MELANGE MANHATTAN VRAC",15],["3770004616541","BIERE HOPFLOD AMBREE 75 CL",7],["3580281186138","PATES VERMICELLES SAVINO PASTA 500 GR",103],["3580281186749","PATES PLOMBS PETIT SAVINO PASTA 500GR",33],["3580281186350","PATES ELICHE N° 35 SAVINO PASTA 500 GR",37],["3580281186398","PATES CONCHIGLIONI N° 39 SAVINO PASTA 500 GR",51],["8002331010330","PANETTONE CLASSIQUE BOITE METAL 500 GR",103],["3580282270096","SOUPE DE POISSON 35% 97 CL",265],["3580284215217","CEPES EXTRA DESHYDRATES BOCAL 40 GR",24],["3328560013290","BABAS AU RHUM 290 GR",25],["2608285000005","HARIBO BOUTEILLE COLA PIK VRAC",2],["3580283512270","PUR JUS MANDARINE ORANGE SANGUINE 1L",30],["2600727000000","NOIX CAJOU TRUFFE GS AROMATISE",14],["3443208003089","VIN BLANC AOP SAINT VÉRAN \"CŒUR DE SILEX\" 75 CL",3],["3162050035108","AGAR AGAR BIO SAINTE LUCIE",18],["3580281265048","PRUNEAUX BIO 33/44 B&S 250 GR",42],["3273191233015","BIERE BLONDE GAMBIERE LA CHOULETTE 33 CL",59],["3580284550387","RILLETTES DE SAUMON 90 GR",6],["8002333018877","SFOGLIETTE ROMARIN 180 GR",10],["2600737000007","NOIX CAJOU CREME OIGNON GS AROMATISE VRAC",15],["3580282213291","CONSERVES POIS CHICHE POITOU CHARENTE 480G",70],["3580281060452","ORGE SEMOULE FINE GRAIN DE FRAIS PQT 1 KG",3],["2609941000001","PALIER SPECIALITE PRUNEAU FRANCE 20/25 + 500GR",29],["3347430020534","FARINE PETIT EPEAUTRE BIO 500GR MOULIN DES MOINES",9],["3760195902141","PETILLANT POMME 75CL",33],["3043033130099","ESCARGOTS TRES GROS 4DZ 250G BOURGOGNE",4],["3302950003320","MOUTARDE A LA TRUFFE MARCEL RECORBET 135 GR",13],["3580288080842","VELOUTE POIREAU POMME DE TERRE BIO 73 CL",3],["3580288080873","VELOUTE BIO PDT EPINARD ARTICHAUTS BIO 73 CL",6],["3760009532113","BIERE \"NONNE\" TRIPLE BIO 75 CL",13],["3580288081092","PUR JUS TROPICAL BIO 75 CL",19],["5425001019267","PETITE FIGURINE ELAN LEE EN CHOCOLAT 40G",16],["3580282135173","PUREE DE TOMATE NATURE SAVINO BOCAL 690G",145],["3760223333633","VIN RGE AOC BORDEAUX \"CHÂTEAU LE BEDAT\" 75CL",22],["3760031901970","CIDRE ARTISANAL BRETON ROSÉ 75 CL",12],["3580288082662","DOUBLE CONCENTRE TOMATE SAVINO 200 G",31],["2600592000006","TRIO DE NOIX DE CAJOU GS AROMATISEES (RECETTE 3)",5],["3580281899953","SEL AU CELERI FLACON BEDROS 84 G",8],["3580288080408","FILETS DE THON HUILE D'OLIVE CITRON ET THYM 130G",13],["3580288084468","TAJINE MÉL.D'ÉPICE SEL POT PET 70GR BÉDROS",14],["3580288084857","PIMENT ROUGE DOUX BEDROS POT 90 G",13],["3580288084482","ORIGAN FRANCE FLACON BEDROS 14 G",29],["3580288084550","POIVRE BLANC GRAIN BEDROS POT 107 G",10],["3580288084567","POIVRE NOIR GRAIN BEDROS POT 86 G",30],["2600723000004","GRAINE DE TOURNESOL VRAC 2,5 KG",5],["3580288087254","CAFÉ 10 CAPSULES ALU PARANA EQUILIBRE 55G",41],["8010939611279","TAGLIATELLES A LA TRUFFE 250GR",1],["3580288087193","VELOUTE POTIMARRON CHATAIGNE BIO 73 CL",43],["3580288087711","BOISSON GAZEUSE BIO GOUT ORANGE 75 CL",17],["0000080042501","DOUBLE CONCENTRE DE TOMATE MUTTI 440G",58],["3580288089623","LA BELLE CHIPS PAYSANNE 135G",160],["3580288088176","LA BELLE CHIPS A L'ANCIENNE 135G",170],["3580288089999","GÂCHE TRANCHEE 500 GR",189],["3770018359205","PASTIS 12 12 70CL",1],["3479189999974","IGP VIN ROSE GARD PAPA POULE BAG IN BOX 3L",2],["3770003760221","COULIS DE FRAISE 156 ML",2],["2609825000004","OLIVE NOIRE FACON GRECE DENOYAUTEE 7KG VRAC",70],["3149070038005","AOC VOUVRAY BRUT RESERVE DE VALMER 75CL",2],["3580288092944","CAFE 100% ARABICA MOULU 250G",48],["3580288092937","CAFE PEROU BIO MOULU 250G",8],["3580288081924","POINTE ASPERGE BLANCHE 110G",11],["3580288094030","BISCUITS CROQUANTS PARMESAN 100G",30],["5430003091852","GINGERJOY BIO 480ML",20],["3580288094306","8 MINI GACHES 400G",53],["3580288094795","ANETH BEDROS FLACON 12G",20],["3580288095310","TUILE BARBECUE 170G",8],["3498760000830","12 CORNETS DE GLACE 150G",2],["3760009532373","BIERE BLONDE BIO NONNE 75CL",7],["3701419701102","BIERE BLONDE CANNETTE 50CL",36],["3580288094757","CANNELLE POUDRE FLACON 24G BEDROS",56],["2608296000001","BONBON BUBBLIZZ VRAC",3],["8413178369671","HALLOWEEN MIX 400G",36],["3580288097468","MELANGE POULET ROTI POT 90 GR BEDROS",45],["2600985000002","ARACHIDES GRILLEES SANS SEL",8],["2600987000000","MELANGE PISTOU 10X1 KG",5],["3580288098304","LENTILLE BELUGA BIO FRANCE GRAIN DE FRAIS 500G",13],["3580288098458","PESTO A LA GENOVESE 190G",64],["3580288098472","SAUCE TOMATE GORGONZOLA 340G",18],["5412956213109","CHOCOLAT AU LAIT BIO 40% TANZANIE 90G",15],["3580288088763","HUILE POUR FRITURE BOUTEILLE 1L",8],["3364610066229","VIN RGE AOC LALANDE POMEROL CHAT VIEUX ORMES 75CL",9],["3580288098779","VINAIGRE D'ALCOOL BLANC 8% 1L",41],["3275179133454","SACHET MACARONS PRALINE COCO 200G",3],["3580288096614","THON ENTIER HUILE DE TOURNESOL 280G",29],["3580288099295","TAGLIATELLES DE KONJAC CHAO'AN 250G",48],["3288570000775","AOP VIN BLANC APREMONT CUVEE MONTAGNE 75 CL",56],["3580288099769","MELANGE FAJITAS POT PET 80GR BÉDROS",14],["3580288102018","GNOCCHI CONTI 500 GR",31],["3038359913563","COUSCOUS MOYEN 2KG LE RENARD",27],["3580288102933","SAUCE SPICY GARLIC 315GR",14],["3305041500616","SEL DE GUERANDE AUX PLANTES LE PALUDIER 250 G",3],["4792038701566","RENUTE THE NOIR PECHE MANGUE 20 PYRAMIDES",16],["3580288099585","CEPES PNE 185GR",10],["2600425000005","AMANDES CHOCOLAT TIRAMISU VRAC",3],["3362872379316","VIN ROUGE AOP MERCUREY LES MARJONS 75CL",7],["3580288100250","MELANGE ZAATAR POT BEDROS 75 G",58],["3580288100274","MELANGE CRUNCHY POT 95 GR BEDROS",9],["2600276000001","MINI ROCHER NOIX DE COCO CHOCOLAT LAIT VRAC",1],["3580288100670","BISCUITS CROQUANTS GOUT TRUFFE",56],["2600416000007","RECETTE COCO MIX",1],["0190298002562","SAUCE PIMENTEE LOUSIANA SMOKED CHIPOTLE 177ML",5],["2600157000007","AMANDES DÉCORTIQUÉES GS WASABI VRAC",2],["3580288103244","SESAME NOIR POT PET 110GR BÉDROS",20],["2600344000001","GUIMAUVE GLACE VRAC",1],["3580288103213","CREME DE POIVRONS APERO&CO 115GR",14],["8413178369916","SEAU CITROUILLE HALLOWEEN 180G",5],["3760395610600","MINI BRUSCHETTE APERITIVE AIL BASILIC 150G",109],["3580288104739","PAIN DE MIE TOAST ROND FIGUE 250G",25],["3329757005425","STEVIA EN POUDRE 150G",16],["3580288105330","MELANGE VINAIGRETTE POT 75GR BEDROS",8],["3580288105712","VELOUTE POIS CASSE CHEVRE BIO 74CL",4],["3580288105620","PATES SPAGHETTI BIO SAVINO PASTA 500 G",58],["3359880100025","VIN BLANC COTES DE GASCOGNE MOELLEUX TARIQUET 75CL",159],["3261570009382","BIERE DE NOEL LA DIVINE 75CL",91],["3760093640978","VIN R AOC CHATEAUN. PAPE DOMAINE GRAVEIRETTE 75CL",8],["5776879022300","BISCUITS BOITE METAL NOEL FORREST FRIENDS 400G",83],["3760078999350","TABLETTE CHOC NOIR FRAMBOISE 90G",16],["5400265043784","ESCARGOTS PRALINE 195 GR",12],["3110846273388","PAPILLOTES NOIR INTENSE 340G",33],["3113010175655","FOIE GRAS ENTIER DE CANARD SUD OUEST IGP 180G",10],["3593580231010","AOP VIN BIO BLANC POUILLY FUISSE LALANDE 75 CL",14],["3527904430759","SAUCE FORESTIERE A LA TRUFFE 180GR",4],["3580288107204","HARICOT OEIL NOIR NON-UE PQT 500GR IDS",5],["6194001480405","DOUBLE CONCENTRE DE TOMATE 400G JOUDA TUNISIE",113],["3286110004160","AMANDES LAIT FLEUR DE SEL 200G",1],["3322214018730","PISTACHES ENROBEES CHOCOLAT LAIT 130G",16],["3770004651566","VIN BLANC AOP VIRE CLESSE PETIT MARTIN 75CL",5],["3267680115517","RHUM AMBRE 70 CL",2],["2600443000001","ORANGETTES DRAGEIFIEES VRAC",1],["2600444000000","CROUSTILLANT COCO VRAC",6],["3517471161415","TRANCHE DE CAKE MARBRE 80G",27],["5713638140042","MALLOWS NOIR FLEUR DE SEL 90G",5],["3330720660626","CONFIT MANGUE PIMENT D'ESPELETTE 100GR",8],["3580288115148","PFA 2026 - DEVANT CAISSE FRTS SECS 210 GR",3],["3580288107068","CAFE GRAINS ESPRESSO 1KG",31],["4995638069795","THE VERT MATCHA 60 GR",4],["3192371104122","AOP VIN RGE ST EMI.GC CHT ST PEYS LES ERABLES 75CL",13],["2609983000007","PALIER AMANDE GRILLEE SANS SEL + 400 GR",9],["2600761000004","CROQUANT CACAHUETES CHOC LAIT CARAMEL STAND",13],["2609974000009","OLIVE KALAMATA DENOYAUTEE GRECE 161/180",12],["3580288107761","CHOCOLAT NOIR 70% COSTA RICA MAISON MONTFEVE 100G",179],["3760119344279","AOP VIN ROUGE BEAUJOLAIS NOUV.PIERRES DOREES 75CL",218],["3663852013184","SPRITZ SANS ALCOOL 75CL",2],["2609976000007","OLIVE VERTE DENOYAUTEE MAROC CAL 22/25",12],["3580288109642","TAB CHOC NOIR AMANDES 200G MAISON MONTFEVE",44],["3580288109871","CRACKER BIO CHIA AVOINE 200G",59],["3580288109956","BRUSCHETTA PIQUILLO MANGUE ET JALAPENO 205 GR",5],["3580288109963","BRUSCHETTA POIVRONS PIQUILLO ET JALAPENO 205GR",5],["2609977000006","OLIVE ALFONSO COLOSSAL PEROU VRAC",7],["3198120000455","VIN ROSE IGP ILE DE BEAUTE BIB 3L",3],["3580281330630","LENTILLE CORAIL FRANCE GDF BIO 500 G",22],["3580288109123","HUILE D'OLIVE AU THYM 250 ML",4],["8005221304472","FOCACCINE HUILE D'OLIVE 100G",8],["3770035612062","TOCCHETTI ROMARIN 250G",16],["6194000240222","HARISSA TUBE 140G TUCAL TUNISIE",44],["3580288111584","MELANGE SALADE TOPPING POT PET 70 GR BEDROS",9],["3580288109611","PEPITES DE CHOCOLAT LAIT 125G B&S",44],["3325490251143","CAFE MOULU ORIENTAL MASSAT PAQUET 250 G",23],["3580280710013","AMANDE CARAMELISEE PAQUET 500 G",10],["3580280710358","POP CORN CARAMELISE PAQUET 200 G",164],["5601560111189","MINI BISCOTTE AU BLE PAQUET 90 G",112],["3580281325056","HARICOT COCO BLANC NON UE GRAIN DE FRAIS 1KG",16],["3263820002006","LENTILLE VERTE DU PUY BOITE 500 G",60],["3580281355152","POIS CHICHE TRES GROS GRAIN DE FRAIS NON UE 1KG",330],["8411578110336","OLIVE FARCIE THON FRUYPER BOITE 300 G",4],["8003407599162","VINAIGRE BALSAMIQUE DE MODENE BOUTEILLE 50CL",28],["3302950104034","VINAIGRE DE VIN ROUGE MARCEL RECORBET BTL 50CL",20],["3302950104010","VINAIGRE DE CIDRE MARCEL RECORBET BTL 50CL",55],["3580281819227","CUMIN MOULU BEDROS COUSSIN 250G",14],["3088540523248","PREPARATION DE MIEL ET GELEE ROYALE 250GR",10],["6921555509357","NOUILLE INSTANTANEE SAVEUR LEGUME JML 75G",18],["8853662040257","HUILE POUR WOK EXOTIC FOOD BOUTEILLE 250ML",7],["8853662005102","VERMICELLE DE RIZ EXOTIC FOOD PAQUET 250 G",52],["3162050013038","AROME AMANDE AMERE SAINTE LUCIE 20ML",8],["8002333010048","GRISS D'OR SESAME PANEALBA SACHET 250G",97],["8002333007888","GRISSINI CORTI HUILE D'OLIVE PANEALBA SACHET 250G",134],["8410223550060","TOURON BLANDO MONERRIS 150GR",41],["7613033496752","AROME SAVEUR HALAL MAGGI BOUTEILLE 200 ML",10],["8853662005003","NOUILLE DE RIZ ASSAISONNEE EXOTIC FOOD PAQUET 300G",27],["2608148000005","BONBON CERISES VRAC",0],["2600153000001","MELANGE JAPONAIS VRAC",50],["2609820000009","OLIVE VERTE CASSEE PIMENTEE VRAC",10],["2600183000002","FRUIT DESHYDRATE PECHE EN MORCEAUX VRAC",0],["2609805000000","OLIVE PIMENTEE A LA TUNISIENNE",21],["2609803000002","OLIVE PIMENTEE A LA PROVENCALE",44],["3297689700056","FIGUES SECHEES PULLED TURQUIE BQ 500G B&S LA PAUSE",81],["3580281270332","RAISIN BRUN SULTANINE 500G B&S PAQUET",46],["3302950102016","SAUCE AIOLI BOCAL 90 GR",30],["3760122100015","PIMENT D'ESPELETTE POT 40G",25],["5410383010131","PAIN EPICES MIEL ET SUCRE PERLE TRANCHE 300GR",38],["3279130106921","MELANGE PAIN D'EPICES FORTWENGER PAQUET 500 G",121],["3612645813210","FRUITS CONFITS MACEDOINE POT 200G",16],["3162050016015","GELATINE ALIMENTAIRE STE-LUCIE SCH 12G",22],["3182384011012","VINAIGRE MELFOR BTL 1L",14],["2600185000000","SPECIALITE AU PRUNEAU 28/33 VRAC",4],["2609831000005","OLIVE NOIRE FACON GRECE VRAC",50],["2600145000002","RECETTE FRUITS CONFITS VRAC",4],["2600971000009","RECETTE MENDIANT",4],["2609841000002","DATTE MEDJOUL +500G (BOITE NOIRE)",292],["2609847000006","PALIER FIGUE LERIDA + 500 GR",0],["2609864000003","PALIER NOIX DE CAJOU G.S. (+400 GR)",35],["3580280775333","CONFITURE ABRICOT DU ROUSSILLON PTITES TARTI 315G",48],["2609897000001","MINI CALISSONS VRAC",1],["3580288085649","BISCUIT MANDORLINI FOURRE AUX AMANDES 200 GR",31],["3760042990079","FEUILLE DE BRICK DIZAINE COMPTOIR CARTHAGE",67],["3580282816072","LITCHIS AU SIROP 255 GR CHAO AN",71],["3580281280546","NOISETTE POUDRE 125G SACH1RECETTE B&S CUISINE",28],["3580281280324","PRALIN HACHE (CROQUANT AMANDE) DOYPACK 125GR B/S",22],["3580281280607","CERNEAUX NOIX INVALIDE 100G SACH1REC B&S CUISINE",27],["3226219009581","BISCUIT COOKIE TOUT CHOCO BIO 200G",11],["3580281282243","GRAINE TOURNESOL DEC CRUE MONO-USAGE 70G B&S",44],["3546270000090","VIN BLANC IGP CÉVENNES SAUVIGNON 75CL",44],["2600254000009","SPECIALITE DE CUBES DE COCO 12.50 KG",3],["3064311061041","FARINE SPECIAL PIZZA PAQUET 1KG",16],["3580281838037","MELANGE ITALIEN PÂTES-PIZZA POT PET 65 GR BÉDROS",16],["3561770008087","ECLATS DE CARAMELS 220GR",7],["3364610044098","VIN ROUGE AOC HT MEDOC CHATEAU SEMONLON 75CL",5],["3221247653201","VIN BLANC AOC GEWURZTRAMINER RÉSER \"JUX\" DEMI SEC",13],["3700225106347","MOGETTE DE VENDEE LABEL ROUGE 500GR",15],["3580280748306","PAIN DE MIE TOAST ROND NATURE 280GR",125],["3173990026361","BISCUIT BIO FOURRE ROND CACAO ALBON 185G",56],["8003407300935","CONDIMENT BLANC AU VINAIGRE BALSAMIQUE MODENE 50CL",7],["3580282816225","CREME DE COCO 400 ML CHAO AN",87],["3580281315163","FEVE ENTIERE PEROU/BOLIVIE PQT 800G",14],["2600255000008","RECETTE PATE D'AMANDE FRUITS DEGUISES AU STAND",9],["2600285000009","MELANGE TONUS VRAC",17],["2609907000007","OLIVE BARESANE PUTTANESCA VRAC",16],["3331362000368","VIN ROSE AOC BANDOL \"LA CADIERENNE\" 75 CL",55],["8714975001208","SUCRE CASSONADE DOYPACK 750GR",74],["8714975998492","SUCRE BLANC PETITS MORCEAUX MI PERLA 1KG",16],["3770001900261","VIN BLANC AOC MUSCADET SÈVRE ET MAINE LIE \"AMBROIS",38],["2609922000006","PALIER SPECIALITE DE PRUNEAU 25/30 + 500GR",1],["2600974000006","CAJOU MIX VRAC",1],["3352260044704","VIN ROSÉ IGP PAYS D'OC \"PETITS VIGNERONS\" GRE 75CL",4],["3580282297086","POIRE AU SIROP LEGER 300 GR",14],["3330720661104","DELICE DE FOIE GRAS AUX FIGUES",13],["3580281080122","MUESLI CROUSTILLANT FRUITS 450 GR",31],["3580280744834","PETITS PAINS GRILLES SUEDOIS COMPLETS BIO 225 GR",37],["7314710478510","GALETTES SUEDOISES DOUBLE CHOCOLAT 150 GR",60],["3258831007676","SAUCE VINAIGRETTE SESAME ET SOJA 350 ML",7],["3580280530024","TISANE BIO DIGESTION 20 SACHETS",31],["3580280748733","PAIN DE MIE GRANDES TRANCHES CEREALES ET GRAINES",244],["2609948000004","PALIER NOIX DE CERNEAUX EXTRA MOITIE FRANCE + 300G",5],["8713627002037","CARRES AUX AMANDES PUR BEURRE 280 GR",32],["2600711000009","MELANGE BABYLONE VRAC",3],["3580281880135","MELANGE VOLAILLE POT 115 GR BEDROS",16],["3580281186268","PATES RUOTE N° 26 SAVINO PASTA 500 GR",43],["3580283512454","PUR JUS GRENADE BIO 75CL",126],["3580283512447","PUR JUS RAISIN BIO 75CL",24],["3279130112687","BONHOMME PAIN D'EPICES ENROBE CHOCOLAT NOIR 200GR",31],["3580281186275","PATES PLOMBS GROS SAVINO PASTA 500 GR",70],["3328560013269","BABAS A LA MIRABELLE DE LORRAINE 290 GR",8],["5412535000137","OLIVE BTE 4/4 NOIRE DENOYAUTEE 34/37 CARTIER",7],["3760047440456","VIN ROUGE BORDEAUX SUPERIEUR AOC \"CHÂT JALOUSIE\"",20],["3770003760214","COULIS MANGUE PASSION BIO 156 ML",16],["3580281405239","RIZ BASMATI BIO COMPLET PQT 500 GR",45],["3580282816379","FEUILLES DE RIZ POUR NEM CHAO AN 400 GR",60],["3580281490457","RIZ LONG BLANC GRAIN DE FRAIS PQT 1 KG",77],["3580282930365","TORTILLA DE BLE 8X20CM CAMARILLO 320 GR",44],["2600742000009","FIGUE SECHEE DE GRECE VRAC",8],["3580281226643","FIGUE LERIDA BIO N°3 GRECE PQT 250 GR",13],["3580282205296","ASPERGES BLANCHES MINIATURES PEROU 110G",23],["3580282930105","SAUCE SALSA MEDIUM CAMARILLO 310 GR",11],["2600335000003","NOIX DE CAJOU EPICES CAJUN GS AROMATISE VRAC",13],["3580281282632","PIGNON DE PIN MONO-USAGE 70GR",37],["5419980016669","MANGUE SECHEE BIO 125 GR",37],["3700900103654","CARPACCIO DE TRUFFE D'ÉTÉ 50 GR",3],["3580288080897","VELOUTE LEGUMES ET PARMESAN BIO 73 CL",15],["3580288080972","VELOUTE CAROTTE CURRY GINGEMBRE BIO 73 CL",7],["3760291570145","BOITE LOSANGE CALISSONS D'AIX 235G REINE JEANNE",7],["3580288081276","NECTAR ABRICOT BOUTEILLE 1L",9],["3580284220648","GOURDE POMME SANS SUCRE AJOUTE 12X90G",13],["3580282135258","PUREE DE TOMATE BASILIC SAVINO BOCAL 690G",63],["3580288082037","PETIT POIS CAROTTES EXTRA FIN 425G",168],["2600246000000","POMME CANNELLE DESHY. VRAC",1],["3580288082266","BISCUITS CROQUANTS C. D'ISIGNY ET CIBOULETTE 100 G",17],["3760150337612","CROZET AIL DES OURS SAVEURS DES ALPES BOITE 400G",17],["3580281899700","POIVRE DU SICHUAN GRAINS BEDROS MOULIN 19 GR",17],["3258831011338","SAUCE VINAIGRETTE VINAIGRE DE CIDRE BIO 350 ML",9],["8056732264007","PROSECCO DOC ROSÉ EXTRA DRY \"CAMPO DEL PASSO\" 75CL",30],["5412983161022","BIERE BELGE TRIPLE BON SECOURS IMPERIAL75 CL",28],["2600754000004","MELANGE CROUSTI BRETZELS VRAC",33],["3580288084628","3 POIVRES GRAINS MOULIN BEDROS 42 G",18],["3580288084246","5 BAIES BEDROS FLACON 38 G",6],["3580288084321","CLOUS DE GIROFLE BEDROS FLACON 26 G",51],["3546270500002","VIN BLANC IGP D'OC CHARDONNAY CUVEE PRESTIGE 75 CL",80],["3580288084871","CARDAMOME VERTE BEDROS FLACON 24 G",8],["3580288084543","PIMENT CAYENNE POUDRE BEDROS FLACON 40G",19],["3580288086196","ARACHIDE AROMATISEE THAÏ 300GR B&S",4],["3580288087261","CAFÉ 10 CAPSULES ALU COPALITA ROND 55GR",39],["3580288088008","FOIE DE MORUE AU BOIS DE HETRE 121G",254],["3260260035755","GALETTE BRETAGNE LA TRINITAINE PAQUET 280G",39],["3580288089975","BRIOCHE TRESSEE 450GR",112],["3580288090308","CANNELLE POUDRE BEDROS POT 54G",48],["3580288089531","SOUPE FROIDE TOMATE MOZZA BASILIC 48CL",5],["3378261100379","VIN ROSE AOP BIO COTES DE PROVENCE LE COTES 75 CL",5],["8003740067281","PÂTES CANNELLONIS ARRIGHI 250 GR",32],["3580288088855","GRAINE LIN DORE BIO GDF 425GR",11],["3580288092609","CHIPS CHAUDRON VINAIGRE DE CIDRE 120G",31],["3018170450492","CASSOULET DE CANARD 1350G",31],["3580288092951","CAFE DECAFEINE MOULU 250G",11],["2609038000006","FRITURE CHOCOLAT NOIR 70%",1],["3580288094696","SAUCE TOMATES ET PETITS LEGUMES TUBE 180G",11],["3580288094917","CANNELLE ENTIERE BEDROS POT 25G",43],["3580288095600","POIS CHICHES FRANCE 265G",133],["3580288096218","BOISSON THE CITRON CITRON VERT 1L",30],["3580288095761","SAUCE TOMATE VEGETARIENNE FACON BOLOGNAISE SAVINO",12],["2609714000009","PALIER SPECIALITE DE PRUNEAU FRANCE 35/40 + 500 GR",6],["3580288095754","SAUCE BASILIC 350G",79],["3580288097192","AIL LAMELLES BEDROS POT PET 55 GR",3],["3580288097758","TUILE POULET BRAISE 170 GR",6],["5425001019205","SUCETTES CHOC LAIT BONHOMME DE NEIGE FROSTY 25G",104],["3331388123652","BOITE 10 MARRONS GLACES 200G",16],["5411333341954","SACHET ETOILES CHOCOL FOURRAGE PATE D'AMANDE 150G",10],["3580288098663","SAUCE TOMATE SECHEE BASILIC SAVINO 340G",38],["3275179091136","SACHET 3 BARRES FEUILLANTINE PRALINE 120G",1],["3275179091129","SACHET 3 BARRES AMANDE PISTACHE 135G",4],["3580288098670","SAUCE NEM CHAO'AN 200ML",27],["8008156301547","VIN ROUGE DOCG BAROLO PATRES 75CL",2],["3580288101448","TARTELETTE FRAISE 125G",40],["3580288101837","BROWNIE PEPITES CHOCOLAT 285 GR MAISON DES DELICES",17],["3322214013803","PULPES FRAMBOISES ET POIRE CHOCOLAT 150 GR",13],["3580288102032","ORECCHIETTE CONTI 500 GR",66],["8005110002083","PUREE DE TOMATE ROSSORO 400G",100],["3580288102919","SAUCE CHIPOTLE 315GR",3],["3580288102858","NOIX CAJOU BIO GS 130GR APERO&CO",9],["3580288102865","PISTACHE BIO GS 80GR APERO&CO",18],["3183280006171","SEL FIN POT 750 GR",51],["3580288102759","SABLE COCO MAISON DES DELICES 150G",44],["3340529763008","IGP VIN ROUGE OC PINOT NOIR LE TRACTEUR 75CL",6],["8720701512016","SACHET SAPIN NOEL CHOC NOIR 150G",18],["3580288100182","SAUCE SAMOURAI SQUEEZER 340G",12],["3580288100038","COURGETTES CUISINÉES LA CONSERVERIE FAMILIALE 520G",6],["2600427000003","CROUSTI MIX VRAC (DAR)",13],["3467661016899","PATE DE FRUITS D'AUVERGNE 300G",66],["2600413000000","MINI ROCHER NOIX DE COCO CHOCOLAT AROMATISE VRAC",2],["8020542119611","JUS DE CITRON 700ML",32],["5430003348161","SUCRE DE FLEUR COCO 300GR",12],["3580288100786","EPINARD EN BRANCHES PNE 240GR",29],["8715035809703","PANKO KIKKOMAN 227 GR",44],["3580288101004","BARRE CEREALE NOISETTE 126GNOISETTE",21],["4792038701580","RENUTE THE NOIR VANILLE 20 PYRAMIDES",13],["3580281897409","FENOUIL GRAINES BEDROS FLACON 28G",9],["3580288103657","BOISSON FERMENTE BIO POMME FRAISE 33 CL",2],["3580288103886","8 CROISSANTS - 320GR",30],["8003655052228","CANTUCCINI AUX AMANDES IGP 200GR",52],["3580288103954","MADELEINE NAPPEE CHOCOLAT LAIT MAISON DES DELICES",22],["3580288104685","BISCUIT CUILLERS PATISSIERS MAIS DES DELICES 300 G",31],["3272931011005","TRIPES AU VIN DU JURANCON 750G",8],["3580288103558","FONDS D'ARTICHAUTS BOCAL 460G ESP",38],["3580288105095","VELOUTE AUX CEPES 73CL",10],["3580288105347","MELANGE KOREAN BBQ POT 100GR BEDROS",7],["3481291032838","TRUFFES FANTAISIES NATURE COCOA BOX 200G",20],["5400265043852","TUILES CHOC NOIR ORANGE 100G",33],["3110846273067","PAPILLOTES LAIT 360G",22],["3580288112796","CARDAMOME POUDRE FLACON 30G BEDROS",8],["8004970152839","PANETTONE MARRON GLACE 750G",19],["3564884031477","CORNET TABLETTES 100G",11],["3580288109604","CHUNKS CHOCOLAT NOIR 125G B&S",15],["3340529263003","VIN BLANC SAUVIGNON TRACTEUR 75CL",6],["3395940565151","VIN RGE PINOT NOIR BOURG AOC MAISON AUJOUX 75CL",17],["3580281282519","CERNEAUX NOIX INVALIDE IDS MONO-USAGE 50 GR",26],["3760287221631","UBE LATTE 170 GR",24],["3701419702024","BIERE IPA HOPFLOD 75 CL",18],["6194001482911","DOUBLE CONCENTRE DE TOMATE 140G JOUDA TUNISIE",46],["8034125103348","CHATAIGNES ENTIERES CUITES BIO BOCAL 210 GR",47],["5713638140028","MALLOWS LAIT CARAMEL SALE 90G",8],["3330720660619","CONFIT DE FIGUES 100 GR",30],["8005190408928","PANETTONE PISTACHE CHOC 750G",39],["3275179182049","BALLOTINS DE CHOCOLATS 215G",1],["3580288107365","INFUSION BRULE GRAISSE 20 SACHETS 36G",23],["3580288107563","MELANGE FAJITAS SACHET DECOUVERTE 25GR",7],["3580288107556","MELANGE GUACAMOLE SACHET DECOUVERTE 20GR BEDROS",29],["3580288107792","GINGEMBRE FINE LAMELLE CHAO'AN 190GR",15],["3580288108317","CHIPS DE PATATE DOUCE 100 GR",82],["3580281223154","DATTE BRANCHEE TUNISIE EXTRA 1 KG",58],["3580288108348","ARACHIDE POUDRE 500GR",16],["3580288108850","TABLETTE 100G CHOC NOIR 70% POINTE DE SEL MAISON",79],["3173283437003","TAB CHOC LAIT CEREALES 100G",30],["3580288107389","LA BELLE CHIPS DE LEGUMES 100 GR",38],["3580288109949","BRUSCHETTA D'ARTICHAUTS 205 GR",25],["3580288110211","SNACKS HOT ROLLS SPICY 100 GR",25],["3580288110204","BOISSON THE PECHE VERRE 33 CL",7],["3580288110181","COLA ARTISANAL 33CL",21],["3580288110761","MAIS GRILLE APERO&CO 500GR",97],["3334861005032","VIN ROSE IGP ILE DE BEAUTE \"MAISON BIANCA\" 75 CL",35],["3436730004211","VIN ROUGE AOP BROUILLY \"B\" DE BROUILLY 75CL",26],["3580288109116","HUILE D'OLIVE AU ROMARIN 250 ML",5],["3580288108928","NOISETTE POUDRE 200 GR",10],["3580288107990","HUILE D'OLIVE MONOVARIETALE PICUAL 500ML",12],["8005110172205","SAUCE TOMATE CLASSICA 400G MUTTI ITALIE",35],["3580288109406","SQUEEZER SAUCE DELUXE 330GR",49],["3580288109543","HUILE D OLIVE VIERGE EXTRA SPRAY 200ML",38],["3580288109314","CHIPS CHEVRE PIMENT ESPELETTE 120G",42],["3580288109321","CHIPS FROMAGE DE MONTAGNE 120G",62],["6194000240208","HARISSA BOITE 380G TUCAL TUNISIE",1],["8015312783260","SAUCE TOMATE CERISE PARMESAN 6% 310GR",23],["3271916966750","BIERE AMBREE JENLAIN 75CL",20],["3580288111287","BOISSON ACE 1L VERRE",6],["8410525260728","MULTIPACK CATRINA HALAL 180G",8],["3580288111720","MINI BROWNIE PEPITES X8 240G MAISON DES DELICES",5],["3580288111751","BISCUITS CROQUANTS CHORIZO 100G",29],["8033891910198","CANTUCCINI TOSCANI IGP 200 GR",1],["2609729000001","MELANGE D'OLIVES DENOYAUTEES ITALIENNES VRAC",1],["3260260200030","MINI ROCHERS NOIX DE COCO LA TRINITAINE POT 400G",26],["3064311041036","FARINE FLEUR DU JURA TYPE 55 PAQUET 1 KG",409],["3580281042250","SEMOULE MOYENNE GRAIN DE FRAIS PAQUET 1 KG",7],["3760150332105","CROZET SARRAZIN SAVEURS DES ALPES BOITE 400 G",40],["3590281252023","PISTACHE DECORTIQUEE 250G B&S CUISINE",9],["8423329300132","CAPRON AU VINAIGRE POT 180 G",20],["3302950104027","VINAIGRE ECHALOTE MARCEL RECORBET BTL 50CL",9],["3258831105518","SAUCE CRUDITE DELOUIS BTL 50CL",17],["3563490110125","MOUTARDE A L'ANCIENNE REINE DIJON POT 190 G",67],["3580281823026","CURRY MOULU BEDROS COUSSIN 250G",9],["3580281824023","GINGEMBRE MOULU BEDROS COUSSIN 250G",1],["3580281848029","PAVOT BEDROS COUSSIN 250G",3],["3580281851623","PIMENT ROUGE DOUX BEDROS COUSSIN 250G",6],["3580281862421","SESAME BLANCHE BEDROS COUSSIN 250G",10],["3580282213093","MACEDOINE LEGUMES GUSTADEA POT 340 G",49],["6921555571866","NOUILLE INSTANTANEE SAVEUR BOEUF BOL 116 G",44],["8853662040271","HUILE DE SESAME EXOTIC FOOD BOUTEILLE 250ML",17],["8710502470035","COOKIE PEPITE CHOCOLAT FOURRAGE NOISETTE PQT 200G",95],["3580281010068","FARINE SEMI COMPLETE BIO FLEUR DU JURA PAQUET 1KG",48],["2608156000004","BONBON HARIBO SCHTROUMPH PICK VRAC",0],["2608110000002","BONBON HARIBO COCOBAT VRAC",20],["2608116000006","BONBON HARIBO ROTELLA NOIR VRAC",15],["2608140000003","BONBON TROLLI URSULA ET ENCRE VRAC",2],["2608401000001","BONBON FRITES VRAC",0],["2601455000003","FRUIT CONFIT CITRON CUBE VRAC",6],["2600306000001","SPECIALITE PRUNEAU FRANCE 20/25 VRAC",1],["2600186000009","RAISIN THOMPSON JUMBO VRAC",10],["2609812000000","OLIVE TAILLADEE VIOLETTE MESKI PIMENTEE",27],["3297689700049","FIGUES SECHEES LERIDA TURQUIE BOESOOG BéS LA PAUSE",134],["3113070008061","PRUNEAUX AGEN 33/44 POT CDP 1 KG",37],["3580281890141","POIVRE BLANC MOULU BEDROS POT 100G",4],["3471321042005","MARRONS CUITS BOCAL 420 GR.",131],["3580283510252","PUR JUS POIRE BOUTEILLE 1L",22],["3328560408065","BARRE DE NOUGAT B 100G",47],["3612645567212","FRUITS CONFITS BIGARREAUX POT 200G",10],["3580281070154","BOULGOUR GROS GRAIN DE FRAIS PAQUET 1 KG",48],["3529820000030","OREILLETTE GLACE BQE 200 G",31],["2600105000004","FRAISE ENTIERE DESHYDRATEE VRAC",3],["2600155000009","POIRE TRANCHE DESHYDRATEE VRAC",2],["2600287000007","ARACHIDE WASABI VRAC",13],["2608182000009","MARINADE ANCHOIS AIL STAND",1],["5414252002746","GAUFRE LIEGEOISE SUCREE 275G",15],["3580280775326","CONFITURE FRAISE DE DORDOGNE PTITES TARTINES 315G",43],["2600401000005","NOISETTE CARAMELISEE VRAC",0],["4008615718781","BOUCHEES DE STOLLEN AU MASSEPAIN 350 GR",91],["3580281770191","CONFIT DE MANGUES AUX PIMENT D'ESPELETTE 110G",3],["3770003760061","COULIS FRAMBOISE/MURE 156ML",11],["3580282816607","CHAMPIGNONS NOIRS SECHES ENTIERS 80G CHAO AN",18],["3580281220047","NOIX DE COCO RAPEE 500G B&S CUISINE",49],["3580281280904","RAISIN GOLDEN 125G SACHIRECETTE B&S CUISINE",42],["3580281280645","NOIX PECAN DOYPACK 1 RECETTE 100 GR B/S",29],["3580281280683","PEPITES CHOCOLAT 125G SACH1RECETTE B&S CUISINE",103],["3580281280881","RAISIN CORINTHE 125G SACH1RECETTE B&S CUISINE",21],["3580281280706","PIGNON 100G SACH1RECETTE B&S CUISINE",82],["3226219003763","BISCUIT NAPPE CHOCO LAIT BIO 200G",15],["3580281282120","CRANBERRIES MOITIE MONO-USAGE 70G B&S CUISINE",25],["3546270000021","VIN ROSE IGP SYRAH - CEVENNES 75CL",5],["3546270000014","VIN ROUGE IGP CEVENNES CABERNET SAUVIGNON 75CL",25],["3760010611548","PALETS DE CHOCOLAT NOIR DESSERT 200 GR",61],["8017070361148","PATE ITL 500GR CASA MILO 114 CORIANDOLI",5],["3162050022306","PATE SAVEUR PISTACHE 320 GR",10],["3580281750629","PIMENTS FORTS 720ML. LES COMPTOIRS DE CARTHAGE",16],["3198129277254","VIN ROUGE AOC CAHORS \"PIERRE ESPIRAC\" 75CL",4],["3173990026354","BISCUIT BIO BATONNET CHOCO LAIT ALBON 125G",26],["3580282350071","FILET MAQUEREAUX MOUTARDE A L'ANCIENNE 169GR",87],["2609713000000","PALIER GUIMAUVE OURSON +500G",35],["8032542743000","RIZ CARNAROLI PAQUET 500GR",43],["3331457707509","VIN ROUGE AOP SAINT JOSEPH \"CHAMPTENAUD\" 75CL",7],["2609248000001","TROLLI SERPENTIN",0],["3162050006115","VANILLE BOURBON EXTRA LONGUE 1 GOUSSE",16],["3305041100625","SEL DE GUERANDE 250GR LE PALUDIER",28],["8411547211538","EAU MINERALE SOLAN DE CABRAS PACK 6 X 33 CL",65],["8410337323031","VIN ROUGE DOC RIOJA \"MONTECILLO CRIANZA\" 75CL",13],["8000976007517","TABOULE BASE SEMOULE 1 MIN BTE 300GR",4],["3580281230169","CUBE DE NOIX DE COCO TENDRE 220 GR LA PAUSE B/S",16],["3267980005372","VIN BLANC AOC PINOT GRIS \"PRESTIGE\" 75CL",34],["3263530021311","CREMANT D'ALSACE AOC PIERRE SPARR RESERVE BRUT 75C",5],["3088541000304","MIEL FLEURS CREMEUX 375G",10],["3580288094924","HUILE DE COCO BIO SRI LANKA 225ML - 206G",13],["3299152386217","VIN ROSÉ IGP VAR GRIS \"LES CÉPAGES DU GOLFE BIB 3L",37],["6970584260975","THE VERT TOUR DE DRAGON 200 GR",14],["5411128005535","SPECULOOS TRADITIONNEL 225 GR",39],["3088541002957","MIEL DE FLEUR SQUEEZER 250 GR",35],["3760230813364","VIN ROUGE AOC CÔTES DU RHÔNE \"CAVE DU FORUM\" 75 CL",52],["8002333010710","GRISSINI RUBATA ALL OLIO OLIVA 250 GR",33],["2600708000005","MELANGE RAISINS JUMBO VRAC",36],["3580281450024","RIZ CAMARGUE IGP BIO DEMI-COMPLET 500 GR",32],["3580281450079","RIZ DE CAMARGUE IGP BIO ROUGE GRAIN DE FRAIS 500 G",29],["3580281232804","MELANGE ESSENTIEL BIO DOYPACK 125 GR B&S",8],["3443050000106","VIN BLANC AOC POUILLY-FUISSÉ \"VIEILLES VIGNES\" 75C",7],["3352260191309","VIN BLANC IGP BIO PAYS D'OC CHARDONNAY BE BIO 75CL",7],["3580280748702","PAIN DE MIE PETITES TRANCHES NATURE 500G",52],["3580280748757","PAIN BURGER BUNS GEANTS X4 330 GR",65],["3580281080177","CORN FLAKES BIO 300 GR",9],["3580281080184","GRANOLA BIO CHOCOLAT AMANDES 375 GR",29],["3580281186053","PATES SPAGHETTI N°5 SAVINO PASTA 500 GR",102],["3580281186589","PATES FARFALLE N°58 SAVINO PASTA 500 GR",113],["3580281186466","PATES GNOCCHETI SARDI N°46 SAVINO PASTA 500 GR",54],["3580280775609","CONFITURE BIO ALLEGEE PECHE 255 GR",13],["8714975998508","SUCRE POUDRE BIO BLOND PUR CANNE 500GR",10],["3162050035177","VANILLE MADAGAS BIO 1 GOUSSE",13],["3580284550394","RILLETTES DE THON AU POIVRE SICHUAN 90 GR",4],["2600731000003","RECETTE RAISIN CRIMSON JUMBO",0],["3580281250273","PIGNON DE PIN BIO 100 GR B&S",26],["6266717101322","SAFRAN FILAMENTS BEDROS 1 GR",23],["3576730491434","CAFE EXPRESSO CLASSIQUE 36 DOSETTES",5],["6921555521274","NOUILLE UDON SACHET 500 GR",34],["2609956000003","PALIER NOIX DE CAJOU NATURELLE (+400GR)",118],["3580281893128","POIVRE NOIR GRAIN BEDROS COUSSIN 250 GR",19],["3580283048625","BOUQUETS GARNIS *5 BIO 15 GR",42],["3580282213161","LENTILLES CUISINEES LA CONSERVERIE FAMILIALE 680G",49],["8018370001529","POLENTA AUX LEGUMES CASALE PARADISO 250 GR.",9],["3038359010576","SEMOULE MOYENNE LE RENARD 2 KG",29],["3760301341116","VIN ROUGE IGP PAYS D'OC SYRAH \"TICKET\" 75 CL",19],["3580282205258","ASPERGES BLANCHES PELEES BOCAL 320G",51],["3580282816065","ALGUES SECHEES CHAO AN SACHET 28G",18],["3760009532410","BIERE \"NONNE\" IPA BIO 75 CL",24],["3277762507215","CHAMPAGNE BRUT \"VEUVE LEROY\" SPÉCIALE RÉSERVE",13],["3580284220655","GOURDE FRUITS PANACHES SANS SUCRE AJOUTE 12X90G",18],["5413023034559","BIERE KRIEK \"SILLY\" 25 CL",18],["3580288082273","BISCUITS CROQUANTS COMTE ET POIVRE 100 GR",16],["3360920101179","CIDRE BRUT ARTISANAL NORMANDIE LA BRIQUE 75 CL",45],["3760301340614","VIN BLANC IGP PAYS D'OC VIOGNIER \"TICKET\" 75CL",40],["3273191233046","BIERE TRIPLE GAMBIERE LA CHOULETTE 33 CL",40],["3580288082990","THYM FRANCE IGP FLACON BEDROS 16 G",26],["3580288080590","FILETS MAQUEREAUX GRILLES AU NATUREL",117],["3580288083188","FEUILLES DE LAURIER BIO ETUI 20G",13],["3258831011321","SAUCE VINAIGRETTE PIMENT ESPELETTE 350 ML",6],["3289195000140","PINK TONIC 33 CL",5],["3580288084345","CURCUMA MOULU BEDROS POT 80 G",35],["3580288084383","ESTRAGON FRANCE FLACON BEDROS 9 G",9],["3580288084475","FLACONS 36GR MUSCADE POUDRE BEDROS",31],["3580288084833","MELANGE INDIEN POUR TANDOORI POT PET 76 GR BÉDROS",19],["3580288084635","PERSIL FRANCE POT BEDROS 18 G",14],["3332418009410","VIN BLANC CHABLIS AOC 75CL",6],["3580288086707","POIS CHICHE A LA TOMATE LA CONSERVERIE FAMILIALE",1],["3580288087285","CAFÉ 10 CAPSULES ALU DECAFEINEES A LEAU 55G",41],["3580288087247","CAFÉ 10 CAPSULES ALU TACANA INTENSE 55GR",47],["3303293301876","BLAYE CÔTES DE BORDEAUX AOC \"CHÂTEAU JUSSAS\" 75 CL",27],["3580288087124","NOIX DE BRESIL DECORTIQUEES BIO B&S 130G",61],["3580288087131","NOIX DE PECAN BIO B&S 100G",38],["8007945001019","PRIMO PANE ROMARIN 140GR",214],["4792038701016","RENUTE THE EARL GREY 25 SACHETS 50G",35],["4792038700958","RENUTE THE VERT JASMIN 20 PYRAMIDES 32G",60],["4792038700934","RENUTE THE NOIR ORANGE 20 PYRAMIDES 32G",12],["3580288086943","SOUPE DE POISSON ET LANGOUSTINE 97 CL",194],["3580288087681","LIMONADE BIO 75 CL",225],["3760167390174","IGP MEDITERRANEE BIO SSA \"TAVANS\" 75 CL",23],["3580288087957","CHIPS DE CRABE 80 GR",7],["3299514161025","POULET CURRY COCO BOC 300 G",17],["3347430019958","FARINE DE POIS CHICHE BIO 500GR MOULIN DES MOINES",22],["8005110005404","DOUBLE CONCENTRE TOMATE MUTTI TUBE 130 GR",135],["3700749309538","SPARKLING LEMON BIO 33 CL",22],["3760244111661","EAU MINERALE PETILLANTE VELLEMINFROY 1L",100],["3580288090001","BOISSON AMANDE 1L",51],["3580288089852","POIVRONS ROUGES GRILLES 220GR LES COMPTOIRS DE C.",14],["8003740202194","PATES OEUFS LASAGNES ARRIGHI 500 GR",8],["2600896000009","NOIX CAJOU AIL ET PIMENT GS AROMATISE VRAC",27],["3105560062608","NOUGAT DE MONTELIMAR 150 G",7],["8008156000457","VIN ROUGE DOCG BARBERA D'ASTI 75CL",12],["3580288092234","MOULINE DE LEGUMES ANCIENS BIO 74CL",4],["3580288092241","VELOUTE 10 LEGUMES 2X30CL",19],["3155700007549","HUILE COLZA PIMENTEE SPECIAL PIZZA 250ML",8],["2600508000007","NOIX DE CAJOU CARAMELISEE COCO VRAC",1],["3580288093033","HARICOTS VERTS EXTRA FIN 180G",37],["2600724000003","DATTE MEDJOUL MAROC LARGE EXTRA",6],["3580288094764","CIBOULETTE FLACON BEDROS 5 G",18],["3580288094740","AIL SEMOULE FLACON BEDROS 56 G",69],["3580288095303","PETALES SALES 75G",21],["3580288095419","PUREE DE TOMATES SAVINO 3X200G",35],["3580288095129","TORTILLAS 30CM *18 COMPTOIRS DE CARTHAGE 1.62KG",35],["3580288095617","LENTILLES VERTES FRANCE 265G",46],["2600406000000","PISTACHE GS AROMATISEE CAJUN VRAC",0],["2600407000009","PISTACHE GS AROMATISEE CURRY VRAC",2],["3701419701119","BIERE IPA CANNETTE 50CL",31],["3445720000140","VIN ROSE AOP COTEAUX D'AIX EN PROVENCE \"PERLINE\"",2],["3149070037473","AOC VIN ROSE D'ANJOU LES ROCHES BLANCHES 75CL",2],["8018370013621","RISOTTO AU SAFRAN NATURALMENTE 250 GR",14],["3580288094825","CUMIN MOULU FLACON BEDROS 34 G",42],["3580288094849","FLACONS 40GR PAPRIKA DOUX BEDROS",36],["3580288095747","SAUCE AUX OLIVES 350G",11],["3580281898352","CORIANDRE FEUILLES BEDROS FLACON 9 G",18],["3760093638050","VIN ROUGE COTES DU RHONE VILLAGES QUERADE 75CL",14],["3580288097215","ARACHIDE ENROBEE SEL & POIVRE DOYPACK 200 GR",22],["3580288097529","BOITE ASSORTIMENTS CHOCOLATS LAIT NOIR 210G",11],["5425001019182","SUCETTE CHOCOLAT PERE NOEL BONNET ROUGE 25G",150],["2600988000009","AMANDE DECORTIQUEE FRANCAISE",30],["3580288097857","CURRY ROUGE BEDROS FLACON 40 GR",20],["3580288094771","CURRY FLACON BEDROS 42 G",37],["3580288098229","SEL ET BALES ROSES MOULIN 78 GR BEDROS",6],["3580288098427","PESTO CALABRESE 190G",22],["3580288098441","PESTO ROSSO 190G",63],["3580288098564","BISQUE DE HOMARD MSC 490G",44],["3580288095877","PUR JUS CLEMENTINES ESPAGNE 1L",75],["3580288098748","HUILE DE COLZA BOUTEILLE 1 L",39],["3580288098861","SAUCE TANDOORI 410G",2],["3580288098724","THON BLANC NATUREL MSC 112G",27],["3580288099653","ARTICHAUTS GRILLES COUPES 180GR",37],["3580288101851","CAPRES POT 120 GR SAVINO",75],["3580288101882","CHIPS AU CHAUDRON SEL DE GUERANDE 120 GR",67],["3580288102025","MAFALDINE CONTI 500GR",34],["3580288101943","SPAGHETTI CONTI 500 GR",98],["3580288102056","DATTE MEDJOUL MAROC COFFRET 1KG",4],["3580288102384","HUILE D'OLIVE AU BASILIC 250 ML",1],["3580288102568","PATES COQUILETTE 500 G SAVINO N°101 CUISSON RAPIDE",21],["8005110001895","PUREE DE TOMATE DATTERINI MUITI 400G",89],["8005110001901","PUREE DE TOMATE 400G",72],["8720701512030","SACHET SAPIN DE NOEL CHOC LAIT 150G",8],["8720701512023","SACHET PERE NOEL CHOC LAIT 150G",28],["8720701512009","SACHET CHAUSSETTE NOEL LAIT 150G",8],["3580288100205","SAUCE BURGER SQUEEZER 350G",18],["4049366004730","VIN CHAUD HANS BAER 75CL",6],["3580288094818","FLACONS 33GR RAZ EL HANOUT POUDRE BEDROS",21],["2609716000007","PALIER CROUST MIX (DAR) + 400GR",5],["2600266000004","AMANDES CHOC LAIT POUDREE CACAO",8],["3580288100762","INFUSION POMME PECHE 20 PYRAMIDES 32G",15],["3580288100779","INFUSION FRUITS ROUGES 20 PYRAMIDES 32G",11],["3580288101219","MELANGE WOK POT 105 GR BEDROS",12],["3261570009221","BIERE AMBREE LA DIVINE 75CL",12],["0190298002579","SAUCE PIMENTEE LOUSIANA JALAPENO 177ML",8],["3760244111692","EAU MINERALE PETILLANTE VELLEMINFROY SO CL",38],["2600351000001","RECETTE GUIMAUVE CRICK NOIR ET LAIT",4],["3580288103251","PAPRIKA DOUX BEDROS COUSSIN 250 GR",10],["2600342000003","SOURIS CHOCOLAT CARAMEL VRAC",0],["2600345000000","GUIMAUVE BANANE VRAC",1],["3395940562839","VIN ROSE AOP PAYS D'OC SABLE DE CAMARGUE GRIS 75CL",14],["3183280036086","SEL FIN POT 250 GR",45],["3580288103794","QUATRE QUARTS 500GR",34],["2609982000008","PALIER PRUNEAU DENOYAUTE 44/55 +500 GR",66],["8033406260435","PATES 500GR PACCHERI RIGATI GRAGNANO IGP",1],["3580288105590","PATES PENNE SAVINO PASTA SANS GLUTEN 400 GR",21],["3580288104999","CHAPELURE FINE 250G",38],["3760010610145","PALETS CHOCOLAT LAIT CARAMEL DESSERT 200G",6],["3701260600081","BOISSON BIO JOMO PASSION CITRON VERT 35CL",11],["8026755039081","GRESSINS A LA TRUFFE 130G",88],["8001305112056","AMARETTO MARCATI 70CL",2],["0617241101504","HOUMOUS CLASSIQUE MEZETE 200G",4],["3760287221624","PUMPKIN SPICE LATTE 170 GR",31],["8429583023619","SARDINES A LA SAUCE TOMATE PNE 85G MAROC",68],["2608407000005","BONBON MINI TORSADE VRAC",3],["3234780001118","AOP VIN BIO RGE CROZES HERM.MONTS ET COLLINES 75CL",6],["3770004651559","AOP VIN BLANC SAINT VERAN LE PETIT MARTIN 75CL",16],["3580288107082","HARICOT BEURRE TF PNE 220GR KENYA",5],["3580288107686","HUILE D'OLIVE ORIENTALE 250ML",3],["3580288107624","MAIS GRILLE CHILI LEMON 400GR",39],["2609986000004","PALIER ARACHIDES GRILLEES SANS SEL + 500 GR",9],["3215190015803","CREMANT DE LOIRE BRUT IMPETUS 75CL",1],["3580288107754","CHOCOLAT NOIR 85% MAISON MONTFEVE 100G",149],["6191403500960","DATTE BRANCHEE TUNISIE SAHRA 1 KG",35],["3580288108171","MOCACCINO 250G",9],["3580288107976","DATTE BRANCHEE ALGERIE 1KG EXTRA",2],["3580288108577","TRIO DE SESAME BEDROS COUSSIN 250 GR",16],["3580288108898","CHOC LAIT FAMILLE 100G",26],["3580288109703","TAB CHOC LAIT NOISETTE 200G MAISON MONTFEVE",45],["3890288109918","MINI CRACKER BIO TOM MOZZA 110G",7],["3580288110259","MELANGE BIEN ETRE BIO NR DOYPACK 120 GR BS",11],["3156140739007","BIERE PILS METEOR 75CL",13],["3580288110624","TAB CHOC NOIR PATISSIER MAISON MONTFEVE 200G",152],["8421401201209","PIMENTON DE LA VERA LA CHINATA BOITE FER 70G",11],["3332418010966","VIN BLANC AOC PETIT CHABLIS CHABLISIENNE COL 75CL",13],["3580288110631","SABLE BIO GRAINES PEPITES CHOCOLAT MDD 140G",39],["3580288106412","PUR JUS POMME FRANCE CLARIFIE PET 1L",3],["6194001420067","HARISSA BOITE 380G JOUDA TUNISIE",39],["5203432473205","HUILE D'OLIVE MONOVARIETALE KORONEIKI 500ML",52],["6194000240215","HARISSA BOITE 760G TUCAL TUNISIE",14],["3580288110235","MELANGE 4 HUILES 1L",26],["3580288111805","ANTIPASTI POIVRONS GRILLES 190GR",11],["3580288111812","ANTIPASTI LEGUMES GRILLES 190GR",2],["3770031961010","CHICOREE CAFE CHERICO 80G",1],["3580288110778","GRAINES DE TOURNESOL GRILLEES AP&CO POT 500 GR",88],["2609724000006","PALIER AMANDE DÉCORTIQUÉE GS FUMÉE +300G",3],["2608318000002","BONBON GRENOUILLE",0],["2609727000003","OLIVES VERTES & NOIRES DENOYAUTEES AMALFI VRAC",6],["3279130920596","ETOILE A LA CANNELLE FORTWENGER PAQUET 200 G",12],["3279130108390","MINI PAIN D'EPICES AUX FRUITS PAQUET 250 G",10],["3580281520437","ARACHIDE BRUNE GRILLEE SALEE 500G B&S L'APERITIF",27],["3580281232033","MELANGE EXOTIQUE 500G B&S L' APERITIF",2],["3580281325551","HARICOT LINGOT BLANC GRAIN DE FRAIS NON UE 1 KG",141],["3580281325858","HARICOT ROUGE GRAIN DE FRAIS NON UE PAQUET 1 KG",32],["3263820001528","LENTILLE VERTE FRANCE BOITE 500 G",38],["3580281405055","RIZ BASMATI GRAIN DE FRAIS PAQUET 1KG",288],["3580281445051","RIZ ETUVE GRAIN DE FRAIS PAQUET 1KG",79],["8000775000184","RIZ ARBORIO ITALIE CONTIRISO PAQUET 1KG",54],["8411578100153","OLIVE FARCIE ANCHOIS FRUYPER BOITE 300 G",20],["3580281665220","OLIVE NOIRE A LA GRECQUE SAVINO POT 235 G",13],["8411587486224","VINAIGRE DE XERES BOTAVIN BOUTEILLE 50CL",6],["3580281807033","BASILIC FEUILLE BEDROS POT 30G",6],["3580281819234","CUMIN MOULU BEDROS POT 80G",31],["3580282250074","POIVRON PIQUILLO SAVINO POT 225 G",43],["3580283512225","PUR JUS 4 AGRUMES BTL VERRE 1L",27],["3580284311001","AIL APERITIF A LA VINAIGRETTE SAVINO POT 228ML",3],["8853662040202","SAUCE PIMENTEE POUR SALADE EXOTIC FOOD BTL 250ML",5],["2608151000009","BONBON TROLLI COLA LISSE VRAC",0],["2609811000001","OLIVE MELANGE FANTASIA VRAC",15],["2609833000003","OLIVE VERTE FRANCE LUCQUES VRAC",21],["2601464000001","FRUIT CONFIT BIGARREAU ROUGE VRAC",5],["2601466000009","FRUIT CONFIT ORANGE QUARTIER VRAC",3],["2600289000005","MELANGE BIEN-ETRE VRAC",83],["2609867000000","OLIVE SAUCE PISTOU VRAC",5],["3580281232156","MELANGE CARAIBES 500G B&S L'APERITIF",7],["3113071004109","NOISETTE POUDRE 250G BéS CUISINE",45],["3663559100422","CDP PRUNEAUX DENOYAUTES TRES GROS SAC 500G",140],["3025050200115","OLIVE FARCIE POIVRON SAVINO BOCAL 125G",1],["3302950102030","SAUCE TARTARE BOCAL 90 GR",36],["3162050005026","EXTRAIT NATUREL VANILLE STE LUCIE FLACON 20ML",15],["3700490802081","PUR JUS D'ORANGE BRESIL BTL VERRE 1L",4],["3580281590027","MELANGE JAPONAIS 300 GR",25],["2600110000006","ABRICOT SEC DE MALATYA",31],["2600141000006","NOISETTE COQUE VRAC",7],["2600142000005","NOIX COQUE FRANCE",13],["2608179000005","RECETTE MARINADES BANDERILLES ANCHOIS STAND",0],["2608142000001","TROLLI MIMI LA SOURIS VRAC",0],["3580281740224","VARIANTE GUSTADEA POT 210G",26],["8002331008542","PANETTONE AUX PEPITES DE CHOCOLAT BOITE 500 GR",101],["3423182103203","JUS DE POMME AUX EPICES 1L",120],["2600298000003","CRANBERRIES SECHEES EN MOITIES",14],["3580282816324","VERMICELLES HARICOTS MUNGO 100 GR CHAO AN",243],["2600299000002","NOIX DE CAJOU GRILLEE AROMATISEE CURRY VRAC",28],["3580281215463","ARACHIDES DEC BLANCHES CRUES 1KG B&S CUISINE",76],["3580281280928","RAISIN SULTANINE DOYPACK 125G B&S",52],["3770003760085","COULIS 4 FRUITS ROUGES 1S6ML",3],["3580281280102","AMANDE EMONDEE 125G SACHIRECETTE BeS CUISINE",21],["2609703000003","PALIER OLIVE VERTE CASSE PIMENTEE + 500 GR",0],["2609856000004","RECETTE OLIVE VERTE FARCIE ANCHOIS STAND",9],["3580283511419","BOISSON POUR PINACOLADA 1 L",43],["2600195000007","MELANGE 4 AMANDES ENROBEES",2],["3580281020111","GALETTES DE RIZ BIO CHOCOLAT LAIT 100G",46],["3760235150266","VIN ROUGE AOC GRAVES \"PEYRON-BOUCHE” 75 CL",58],["3546270000519","VIN ROSE IGP GARD GRENACHE \"LES VIGNERONS BIB 5L\"",34],["3198129278015","VIN ROUGE AOP CÔTES DU RHÔNE 75 CL",30],["3546270000465","VIN ROUG IGP GARD MERLOT LES VIGNERONS DE QUISS 5L",25],["3663559000005","PRUNEAUX 30/35 CUP 350 GR",12],["3580281771228","BOUILLON DE VOLAILLE BEDROS 80G",120],["3580281415030","TRIO DE RIZ PQT 500 GR",108],["3279130920589","PALETS NOIX DE CAJOU 200GR",6],["3580282225560","HARICOT BLANC BOCAL 280GR. COMPTOIRS DE CARTHAGE",25],["3580282225522","F. VIGNES FARCIES 280GR.LES COMPTOIRS DE CARTHAGE",21],["2600223000009","MELANGE SAMBAHIA VRAC",23],["3215190011270","VIN ROUGE AOC SAUMUR CHAMPIGNY \"TUFFEAU\" 75 CL",15],["8017070771947","PATE ITL 500GR CASA MILO 242 SPAGHETTI NERO",30],["3580281210543","AMANDE EMONDEE 400 G B&S CUISINE",26],["3580282350057","FILET MAQUEREAUX SAUCE MUSCADET 176GR",80],["3580281920015","HUILE DE NOIX VIERGE 25CL",15],["3580280748313","PAIN DE MIE TOAST ROND BRIOCHE 250GR",120],["5414730417352","PETITE FIGURINE CHOCOLAT 25GRS",45],["8002331009952","PANETTONE AUX PEPITES DE CHOCOLAT 1KG",47],["8411547211613","EAU MINERALE SOLAN DE CABRAS 1.5L",306],["3336770007572","SIROP DE GRENADINE FRUITEE 70 CL",25],["3385740018926","VIN ROSE IGP PAYS D'OC \"FAISSE DU LOUP \" 75CL",18],["3258831001896","SAUCE VINAIGRETTE XERES AIL BASILIC 350ML",7],["3580281020135","SON D'AVOINE BIO GRAIN DE FRAIS 500 GR",5],["3088541001264","MIEL BIO CREMEUX 375G",8],["3760159871551","VIN BLANC AOC SAUTERNES CLOS L'ABEILLEY 75CL",3],["2600697000000","MELANGE PEPS VRAC",23],["3142910143501","VIN ROUGE AOC GIGONDAS LES DENTELLES ARMOIRIES 75C",24],["5411333241957","SACHET PETITS BONHOMMES DE NEIGE 150G",17],["3088541000328","MIEL ORANGER 375G",15],["3352260044803","VIN ROUGE IGP PAYS D'OC PETITS VIGNERONS SYRA 75CL",5],["3580281223307","DATTE DENOYAUTEE DEGLET NOUR ALGERIE B&S CUP 400G",96],["3580281665701","OLIVES BIO NOIRES ENTIERES POT 235 GR",9],["6970584261279","THE VERT TOUR DE DRAGON 500 GR",19],["3580280710709","PRALINE ROUGE 12 % AMANDES PQT 500 GR",14],["3385740018933","VIN ROUGE IGP OC \"FAISSE DU LOUP \" 75CL",12],["8002590012915","CRACKERS SALES 250 GR",51],["3580283530069","BOISSON GAZEUSE TONIC 75 CL",24],["3298020494535","VIN ROUGE AOP BIO MINERVOIS LES 3 POINTES 75 CL",16],["3499142295486","VIN BLANC ENTRE-DEUX-MERS AOP \"CHATEAU BOUCHEREAU\"",1],["3580281854136","MELANGE POISSON POT 100 GR BEDROS",13],["3580281186176","PATES MACARONI N°170 SAVINO PASTA 500 GR",44],["3580281186510","PATES COQUILLETTES RIGATE N° 51 SAVINO PASTA 500 G",19],["3580281186091","PATES FETTUCCINE N°9 SAVINO PASTA 500 GR",28],["3580281186367","PATES FUSILLI N° 36 SAVINO PASTA 500 GR",72],["3580281186473","PATES CRESTE N° 47 SAVINO PASTA 500 GR",43],["3580283512478","PUR JUS POMME BIO 75CL",35],["3580282265092","VELOUTE TOMATE BASILIC BIO BTL 73 CL",21],["3580283511686","BOISSON PLANTEUR SANS ALCOOL 1L",41],["6921555509869","NOUILLE INSTANTANEE SAVEUR FRUITS DE MER 104 GR",78],["3198129888375","VIN ROUGE DE CUISINE \"GASTON FOUCART\" 25CL",70],["3088541006689","MIEL CREMEUX DE NOS TERROIRS 1 KG",16],["3580284550400","RILLETTES DE SARDINE AU PIMENT D ESPELETTE 90 GR",5],["3580280775616","GELEE DE GROSEILLES 270 GR",15],["3760178710329","VIN BLANC IGP PAYS D'OC SAUVIGNON TICKET 75 CL",13],["3580282211006","HARICOTS VERTS ENTIERS EXTRA FIN MADAGASCAR 345 GR",79],["8018370001512","POLENTA AUX CHAMPIGNONS CASALE PARADISO 250 GR",20],["3038359010552","SEMOULE EXTRA FINE LE RENARD 2 KG",64],["3580282213123","FLAGEOLET EF FRANCE 420 GR",44],["3185614103396","TUBO STICKS & BRETZELS BIO 300 GR",43],["3580281030509","MELANGE PROVENCAL BIO 400 GR",2],["3149070037077","VIN ROUGE BOURGUEIL AOP \"L'ATTIRE BOUCHON\" 75 CL",16],["3760195902790","PETILLANT POMME FRAMBOISE 75CL",25],["3580288080903","MOULINE COURGETTE ET CHEVRE BIO 73 CL",23],["2609874000000","PALIER MELANGE EXOTIQUE + 500 GR",0],["3120479093468","SACHET 9 PARAPLUIES CHOCOLAT LAIT",46],["3198129905430","VIN BLANC JURANÇON AOP MOELLEUX 75 CL",14],["3198129906130","VIN RGE AOP ST EMILION \"MARQ DE BECHAC\" 2023 75 CL",20],["3580288082952","ARACHIDE COQUE GRILLEE BS SOUS VIDE POT 500 GR",19],["3580288080330","THON BLANC GERMON HUILE OLIVE BOC VERRE 150 G",27],["3340180009958","VDF PINOT NOIR BOUCHARD AINE & FILS 75 CL",106],["2600753000005","FRUITS MYRTILLE ENTIERE VRAC",9],["3580288084413","COLOMBO POT PET 80 GR BÉDROS",10],["3580288084529","PAVOT BEDROS POT 100 G",16],["3580288084536","PERSIL FRANCE FLACON BEDROS 8G",23],["3580288084604","SESAME BLANCHE BEDROS POT 90G",6],["3580288084611","SESAME DOREE POT PET 94GR BEDROS",46],["3580288086189","ARACHIDE AROMATISEE MEXICAIN 300GR B&S",11],["2608232000003","PALIER ARACHIDES GS VRAC +500 GR",31],["3580288086226","MELANGE RIZ, POIS ET LENTILLES 400GR",10],["3580288087230","CAFE 10 CAPSULES ALU MODJO RISTRETTO 55G",50],["3330720660428","PATE A TARTINER NOISETTE CHOCOLAT BLANC 280 GR",16],["4792038700941","RENUTE THE NOIR FRUIT ROUGE 20 PYRAMIDES",13],["4792038700910","THE VERT MENTHE 20 PYRAMIDES 32G",37],["2600757000001","GINGEMBRE CUBE DESHYDRATE VRAC",40],["3198129912513","VIN BLANC AOC MONBAZILLAC \"GRAND MARSALET\" 75CL",24],["4792038701023","RENUTE ROOIBOS EXOTIQUE 20 PYRAMIDES",18],["3580288088435","MIEL DE FLEURS POT 1KG - FANTASIA",30],["3347430020206","FARINE DE CHATAIGNE BIO SOOGR MOULIN DES MOINES",15],["3580288088992","PUREE POMME-POIRE SSA BIO 680 G",7],["3033610018964","CONFIT DE CANARD 4 CUISSES MINI 1110 G",49],["3580288088329","TAPENADINE VERTE SAVINO 190GR",19],["3580288088336","TAPENADINE NOIRE SAVINO 190GR",23],["3580288089654","MELANGE GARAM MASALA POT PET 67 GR BÉDROS",20],["3375190060170","HUILE DE PEPIN DE RAISIN BTL 75 CL",22],["3514122145688","VIN ROSE IGP PAYS D'OC GRIS BLANC G.BERTRAND 75CL",10],["3770009351454","BIERE IPA NEPO 75CL",18],["3563490017615","SAUCE CESAR 230 ML",47],["3364610067158","AOC VIN ROUGE HT MEDOC GRAND CLAPEAU OLIVIER 75CL",12],["3580288089951","LA BELLE CHIPS POULET BRAISE 120G",37],["3249290005464","EAU PETILLANTE PLAISIR FRUITE CITRON-CITR VERT 1L",28],["3067140042052","CHICOREE SOLUBLE 100 GR",8],["8024158010157","LIMONCELLO 30° 50CL",9],["3580288092265","VELOUTE DE TOMATE 2X30CL",6],["3275179091112","SACHET 3 BARRES PRALINE NOISETTE 120G",6],["5060519148346","TISANE HIVER ENCHANTE 20 SACHETS",14],["3580288093774","TRIO DE QUINOA FRANCE GRAIN DE FRAIS 500G",34],["3580288094313","8 MINI GACHES PEPITES DE CHOCOLAT 360G",49],["3580288094122","10 PAINS AU LAIT NATURE 350G",118],["3302950003528","SAUCE BEARNAISE BOCAL 180 GR",13],["3580288096201","BOISSON THE PECHE PET 1 L",105],["8018370013645","RISOTTO A LA TRUFFE NATURALMENTE 250 GR",25],["3580288096522","AIL SEMOULE BEDROS COUSSIN 250G",4],["3580288094887","BASILIC FEUILLES FLACON BEDROS 12 G",15],["3580288096478","SAUCE PROVENCALE SAVINO 350G",43],["3580288096430","SAUCE POI AUB PAR SAVINO 190G",4],["3580288095730","SAUCE AUX CHAMPIGNONS 350G",7],["3580288096713","POIVRE & AIL MOULIN BEDROS 43GR",5],["2600758000000","CERNEAUX DE NOIX US",4],["3395503335184","SUCETTE GUIMAUVE HALLOWEEN 35G",23],["3701265004839","TABLETTES GOURMANDES LAIT FRUITS SECS 90G",20],["3120470188873","BALLOTIN CHOCOLATS ASSORTIMENT LIQUEURS 220G",24],["2600982000005","AMANDE GRILLEE SANS SEL",7],["3580288098205","SEL A LA TRUFFE MOULIN 95 GR BÉDROS",24],["3331388123645","BALLOTIN GROS MORCEAU MARRONS GLACES 250G",19],["3580288098540","SOUPE DE POISSON LABEL ROUGE 73CL",149],["3395940561818","VIN ROUGE AOP COTEAUX BOURGUIGNONS 75CL",33],["3760410030048","VIN ROSE COTES DE PROVENCE PAS SAGE 75CL",3],["5201044012645","LOV LE P'TIT ENCAS FRAISE CHOCOLAT 70G",27],["3272931010978","POULET BASQUAISE 750G",3],["3580288102827","NOIX CAJOU GS 130GR APERO&CO",7],["3580288102841","AMANDE BIO GS 120GR APERO&CO",10],["3580288103015","INFUSION CITRON GINGEMBRE 20 PYRAMIDES 32G",10],["3580288103039","INFUSION 3 MENTHES 20 PYRAMIDES 32G",18],["3580288099783","FLACONS GRAINES DE NIGELLE 48GR BEDROS",7],["3580288099301","BISCUITS PATE A TARTINER 172G",63],["3580288099912","CHOCO DULCE CACAO 182G",11],["3580288099950","MINI CAKES PEPITES DE CHOCOLAT 150G",95],["3580288100199","SAUCE BLANCHE SQUEEZER 340G",25],["3580288100137","SAUCE BARBECUE COREENNE 200ML",16],["3580288099578","LAIT COCO TETRA CHAO'AN 200ML",346],["2609965000001","OLIVE VERTE ENT. BELLA DI CERIGNOLA VRAC",23],["3580288099004","EAU FRUITEE POMME CASSIS FRAMBOISE 1,5L",11],["2600275000002","AMANDES CHOCOLAT NOIR FLEUR DE SEL",4],["3580288100663","KETCHUP 560GR",51],["3580288100755","INFUSION FROIDE HIBISCUS FRAMBOISE 15 PYRAMIDES",1],["2600986000001","MELANGE DELHI VRAC",2],["3580288101059","MELANGE DHAL POT 78 GR BEDROS",8],["0190298002586","SAUCE PIMENTEE LOUSIANA 177ML",9],["2609722000008","PALIER GUIMAUVE CRICK CHOCOLAT NOIR + 300 GR",11],["3760410040108","BIERE WEST COAST IPA ANOSTEKE 75CL",1],["3580288103626","HOUMOUS APERO&CO 115GR",11],["3580288103619","HOUMOUS CITRON BASILIC APERO&CO 115GR",15],["3580288103237","CREME D'ARTICHAUT APERO&CO 115GR",13],["3527904430698","BRISURES DE TRUFFE D'ETE AVEC JUS 25 GR",3],["3527904430728","PESTO A LA TRUFFE D'ÉTÉ 80G",1],["3580288105644","PATES MACARONI BIO SAVINO PASTA 500GR",43],["3328480000400","FLORENTINS CHOC NOIR ORANGE 100G",96],["3701260600012","BOISSON BIO JOMO THE VERT MENTHE CITRON 35CL",33],["3580288106603","BISCUITS AUX CEPES 100 G",45],["3580288106818","SARDINES MARINADE BASILIC CITRON 115 GR",30],["5414730001605","PETITE FIGUR PERE NOEL + BONHOMME NEIGE CHOC 35G",20],["6970584266823","THE VERT MATCHA 60 GR",2],["3580288110549","COUSCOUS AUX FRUITS SECS 400 GR",5],["3701419701867","BIERE TRIPLE CANETTE 50CL 8° DE SUTTER",17],["3701419702000","BIERE ROPFLOD BLANCHE 75 CL",86],["8003030867850","DOC PROSECCO EXTRA BRUT DOMINI 75 CL",17],["6194000240154","DOUBLE CONCENTRE DE TOMATE 400G TUCAL TUNISIE",12],["3328640115654","VODKA 70CL",1],["3580288113410","MORILLES SECHEES SPECIALES 3 ETOILES SACHET 20 GR",79],["2600447000007","BOULES 3 CHOCOLATS",0],["2600448000006","AMANDES FLEUR D'ORANGER VRAC",2],["2600451000000","GRAINE COURGE DECORTIQUEE VRAC NON UE",13],["2600707000006","GINGEMBRE MORCEAU DESHY VRAC",2],["2609984000006","PALIER NOIX DE CAJOU GRILLE SANS SEL + 400 GR",8],["2609985000005","PALIER PISTACHE GRILLEE SANS SEL + 400 GR",14],["3242611105058","SIROP DE NOISETTE 50CL",5],["3580288108546","CAFE COLOMBIE GRAINS 500G",16],["3580288109864","CRACKER BIO 3 GRAINES 200G",75],["3580288109796","CHIPS DE SARRASIN 100G",47],["3701342303879","PRALINE NOISETTE 200G",1],["3580288110228","SNACK HOT ROLLS CHILI LIME 100G",23],["3580288110242","MELANGE ZEN BIO NR DOYPACK 125 GR BS",7],["3580288110273","MADELEINE LONGUE NATURE MAISON DES DELICES 250GR",63],["3701260600272","BOISSON BIO JOMO CITRONNADE GINGEMBRE 35CL",25],["3271916986758","BIERE FRUITS ROUGES JENLAIN 75CL",8],["3479184249265","VIN BLANC IGP GARD CHARDONNAY BIB 3L",19],["3580288110600","TAB CHOC LAIT PATISSIER MAISON MONTFEVE 200G",51],["4013900508442","CHOCO BONBONS LAIT NOISETTE",22],["3215190029923","VIN BLANC AOP TOURAINE \"LA JAVELINE\" COL 75 CL",8],["3760085610385","VIN BLANC IGP COTES DE GASCOGNE UBY BIB 3L",2],["4005967004999","PORRIDGE FRUITS BIO 500G",5],["3580288109130","GINGEMBRE MOULU BEDROS COUSSIN 200G",12],["3580288108720","GAUFRETTES NOISETTE CACAO 400G",63],["8002333010024","GRISS D'OR ROMARIN 250G",43],["3580288109338","CHIPS NATURE MULTI PACK 6X30G",79],["3580288106429","PUR JUS MULTI FRUITS PET 1L",39],["3271916956751","BIERE BLONDE JENLAIN 75CL",41],["4005967007662","PORRIDGE CACAO BIO 500G",4],["3217450007689","PICKLES OIGNONS ROUGES 325GR",16],["3580288111577","MELANGE TZATZIKI POT 60 GR BEDROS",9],["3528960022407","BOITE 12 MINI BOUCHEES AU BEURRE 108 GR",10],["5410769804248","BIERE CHOUFFE 0% 33CL",36],["3770031961546","CHICOREE GUARANA CHERICO 80G",4],["2600436000001","POIS CHICHES SUCRE PAVOT",4],["8002331005565","PANETTONE BOITE CARTON 900 G",1304],["9410282208789","MANTECADOS LA ALACENA BIE 700GR",194],["5601560111226","MINI BISCOTTE AU BLE INTEGRALE PAQUET 90 G",70],["3580281570005","NOIX DE CAJOU GS 350G B&S L' APERITIF",14],["3580281570074","MELANGE LYON GS 350G B&S L'APERITIF",13],["3051106605016","BEURRE DE CACAHUETES DAKATINE POT 500 G",52],["3580280805153","AROME DE FLEUR D'ORANGER BOUTEILLE 1L FANTASIA",18],["3520281622502","SEMOULE MOYENNE SAC SKG FANTASIA",1],["3580281270431","RAISIN BLOND 500 GR B&S CUISINE",51],["3258831105501","VINAIGRETTE MOUTARDE A L'ANCIENNE DELOUIS BIL 50CL",20],["3580281825020","RAZ EL HANOUT BEDROS COUSSIN 250G",10],["8410313315869","HARICOT GEANT CIDACOS POT 400 G",161],["8410313335812","LENTILLE CIDACOS POT 400G",45],["8410313325813","POIS CHICHE CIDACOS POT 400 G",338],["3580282930044","TORTILLA CHIPS NATURE CAMARILLO PAQUET 200G",189],["3162050004012","SUCRE VANILLE SAINTE LUCIE SACHET 5X7.5G",70],["3162050014011","AROME FLEUR ORANGER SAINTE LUCIE FLACON 250ML",19],["8002333009240","GRISSINI CORTI NATURE PANEALBA SACHET 250G",58],["3663559000029","JUS DE PRUNEAU D'AGEN BOUTEILLE 75 CL",111],["3580283512249","PUR JUS PAMPLEMOUSSE ROSE BIL VERRE 1 L",77],["3507570020010","FLAN VANILLE SACHET 50G",21],["8410223550053","TOURON DURO MONERRIS 150GR",24],["8853662040141","SAUCE SOJA SUPREME EXOTIC FOOD BOUTEILLE 250ML",76],["8853662040189","SAUCE D'HUITRES SUPREME EXOTIC FOOD BTL 250ML",58],["2600317000007","BONBON CARAMEL AU BEURRE SALE VRAC",0],["2608104000001","GUIMAUVE OURSON LAIT VRAC",41],["2608106000009","GUIMAUVE OURSON BLANC VRAC",6],["2608115000007","BONBON HARIBO DRAGIBUS SOFT VRAC",2],["2608118000004","BONBON HARIBO FRAIZIBUS VRAC",1],["2608121000008","BONBON HARIBO SCHTROUMPFS VRAC",1],["2608315000005","BONBON MINI OURSONS LISSES VRAC",0],["2601456000002","FRUIT CONFIT ORANGE CUBE VRAC",5],["2600179000009","DATTE BRANCHEE JORDAN RIVER VRAC",15],["2600166000005","SPECIALITE AU PRUNEAU 25/30 AGEN VRAC C/10 KG",4],["2600172000006","RAISIN SEC GOLDEN JUMBO VRAC",25],["2600174000004","LUPIN EN SAUMURE VRAC",24],["2600130000000","MANGUE LAMELLE DESHYDRATEE VRAC",6],["2600101000008","KIWI TRANCHE DESHYDRATE VRAC",1],["2609869000008","OLIVE VERTE CASTELVETRANO ITALIE VRAC",21],["2608108000007","BONBON HARIBO FLANBOTTI VRAC",1],["8009149000119","POLINTE BRAMATA PAQUET 1KG",15],["8000024410023","RIZ BASMATI SAC 5KG",14],["3580283512201","PUR JUS D'ORANGE BRESIL BTL VERRE 1L",138],["3328560408010","BARRE DE NOUGAT A 100G",79],["3580281040287","COUSCOUS FIN SAC 5KG FANTASIA",3],["3580281893326","EPICE PAIN D'EPICES SACHET 100 G",14],["3580280806044","SIROP GLUCOSE FRUCTOSE GOUT MIEL POT 1KG FANTASIA",5],["3580281590386","MELANGE TOKYO 300 GR",25],["2600122000001","FIGUE LERIDA VRAC",11],["2600125000008","ANANAS TRANCHE DESHYDRATE VRAC",7],["2600132000008","NOIX CERNEAUX MOITIE FRANCE VRAC",1],["2600149000008","FIGUE BAGLAMA VRAC",3],["2600160000001","PISTACHE GRILLEE VRAC",17],["2600319000005","POMME DESHYDRATEE EN TRANCHE VRAC",0],["2608177000007","RECETTE MARINADE ANCHOIS ORIENTALE STAND",0],["3606242000005","PALIER ARACHIDE CARAMELISEE +1 KG",16],["2609873000001","PALIER PISTACHE G.S. + 400 GR",41],["2600194000008","ABRICOT SEC NATUREL VRAC",4],["3580280775357","CONFITURE MYRTILLE DU CANADA PTITES TARTINES 315 G",38],["3580280775388","CONFITURE DUO DE CERISE LES PTITES TARTINES 265G",10],["3580288085625","BISCUIT AMARETTI FOURRE AUX AMANDES 200 GR",25],["3580282930075","CAMARILLO PIMENT JALAPENO 160GRMAR",29],["3580282240020","CARDONS LYONNAIS AU NATUREL 420G",16],["3580282816126","POUSSE DE BAMBOU 180G CHAO AN",16],["3580282816140","EPIS DE MAIS 190G CHAO AN",9],["3580281280249","NOIX COCO RAPEE 100G SACH1RECETTE B&S CUISINE",34],["3580281280744","PISTACHE CRUE EMONDEE 100G DOYPACK B&S",17],["2600692000005","MELANGE MEXICAIN VRAC",20],["3302950002071","MAYONNAISE BOCAL 250 GR",64],["3580281238714","CERNEAUX NOIX MOITIE HORS UE B&S 350 GR",309],["5411333441951","SACHET BONHOMME DE NEIGE&PERE NOEL 150G",7],["3580281215364","ARACHIDES DEC BRUNES CRUES 1KG B&S CUISINE",57],["2600188000007","RAISIN RED CRIMSON JUMBO CHILI 10 KG",11],["3663559000012","JUS DE PRUNEAU D'AGEN BIO 75CL",2],["3162050026373","NAPPAGE CARAMEL 200ML",22],["3269210256264","VIN ROSÉ AOC CÔTEAUX VAROIS EN PROVENCE \"ST LOUIS\"",31],["3580281771204","BOUILLON DE BOEUF BEDROS 80G",56],["5411333541958","SACHET PERE NOEL PLEIN 150GR",1],["3258831001858","SAUCE VINAIGRETTE AU VINAIGRE BALSAMIQUE 350ML",33],["3580281845042","ORIGAN FEUILLE POT PET 20 GR BEDROS/CT 14",27],["3065620027308","PATE OEUFS 730 COROLLES 250G BELLE ALSAC",14],["3580288091022","THON NATUREL ALBACORE BTE 1/4",746],["8411547213310","EAU MINERALE SOLAN DE CABRAS 1.5L",162],["3503810000323","NOIX COQUE GRENOBLE BIO 500G",27],["3336770007558","SIROP DE FRAISE FRUITEE 70 CL",12],["3580281020180","MILLET DECORTIQUE BIO GRAIN DE FRAIS BIO 500G",15],["2600284000000","RECETTE BONBONNIERE 1 KG",8],["3474340022447","POUDRE CACAOTEE BIO 400GR OKAKAO",5],["3701184002978","PUR JUS DE YUZU 100 ML",1],["3088541000298","MIEL DE FLEURS 375G",20],["2600273000004","NOIX CERNEAUX LIVERMORE USA VRAC",6],["8437020605274","FIGUE SECHE CALABACITA BLANCHE PQT 500 GRS",147],["2609927000001","PALIER MELANGE BIEN ETRE + 500 GR",1],["3336770067743","SIROP DE COCKTAIL AGRUMES 70 CL",9],["2609937000008","MELANGE DUO GOURMAND + 500 GR",3],["2600283000001","BONBONS VRAC STAND + 600 GR",80],["3580280775487","CONFITURE DE MARRONS MORCEAUX 270 GR",25],["3279130112670","BONHOMME PAIN D'EPICES ENROBE CHOCOLAT LAIT 200 GR",23],["8002333011984","GRISSINI BIO 200 GR",27],["3580281471159","RIZ THAI GRAIN DE FRAIS 1KG",323],["3580281815045","CORIANDRE GRAINE BEDROS POT 55 GR",5],["3580281230862","CRANBERRIES ENTIERES BIO DOYPACK 100 GR B/S",24],["3580281232736","MELANGE PEPS DOYPACK BIEN ET BON 180 GR",22],["3580280748764","BRUSCHETTA 400 GR",45],["3479181204090","VIN BLANC AOP CÔTES DU RHÔNE \"INTUITION\" 75 CL",55],["3580280748719","PAIN DE MIE GRANDES TRANCHES NATURE 550 GR",121],["3198129882823","VIN BLANC CUISINE GASTON FOUCART 25 CL",315],["8005172400148","PROSECCO DOC SPUMANTE BRUT BIO 75CL",9],["3580281186527","PATES COQUILLETTES N° 252 SAVINO PASTA 500 GR",81],["3580281186039","PATES CAPELLINI N° 3 SAVINO PASTA 500 GR",18],["3580281186886","PATES TAGLIATELLE A NIDO N° 88 SAVINO PASTA 500 GR",33],["3580281912164","HUILE OLIVE NYONS AOP BIDON 500 ML",4],["2600718000002","NOIX DE CAJOU GRILLÉES À SEC GOÛT PAPRIKA",13],["3580281280409","MAIS POP CORN DOYPACK B/S 200 GR",60],["3580281930038","HUILE DE COCO BIO DESODORISEE 500 ML",5],["8423329002166","OLIVES RONDELLES NOIRES PEDRIZA 170 GR",30],["3580282260417","CHAMPIGNONS EMINCES FRANCE 230 GR",22],["3580282297130","COCKTAIL DE FRUITS AU SIROP LEGER 360 GR",13],["3580282264996","MOULINE DE LEGUMES DU POTAGER BIO 73 CL",31],["3576730492547","CAFE EXPRESSO INTENSE 36 DOSETTES",2],["3580282930402","KIT BURRITOS CAMARILLO 510 GR",1],["3142910003911","VIN ROUGE AOP VACQUEYRAS LES DENTELLES 75 CL",57],["3142910145239","VIN ROUGE AOP BEAUMES DE VENISE LES DENTELLES EN",60],["8002333018839","SFOGLIETTE HUILE D'OLIVE 180 GR",11],["3580282213284","CONSERVES MOGETTE DE VENDEE AU NATUREL 480G",39],["3580282213185","HARICOTS BLANCS TOMATE CONSERVERIE FAMILIALE 680G",10],["3580282390053","THON LISTAO ENTIER MSC 130 GR",33],["3580282280095","MAIS CROQUANT GRAINS FRANCE S/VIDE BOITE 1/2",40],["3580281021002","BLE DUR PRECUIT GRAIN DE FRAIS 500 GR",14],["3326900501810","VIN ROUGE AOP CÔTES DU ROUSS \"CHÂT PLANÈRES 75 CL",1],["3760010130285","BIÈRE BLONDE BIO \"ARMEN\" 75 CL",24],["3183280031319","BICARBONATE ALIMENTAIRE ETUI 400 GR",26],["3580281232231","MELANGE SALADE PIGNON/TOURNESOL/COURGE 60 GR",8],["3258831009236","MAYONNAISE A LA TRUFFE MARCEL RECORBET 180 GR",11],["3580288080880","SOUPE THAILANDAISE 73 CL",26],["2609858000002","PALIER MELANGE CANADIEN + 500 GR",1],["2609875000009","PALIER MELANGE MEXICAIN +400 GR",59],["3580288081023","CEPES BELLES TRANCHES SECHES SACHET 40G",23],["3580282110804","PULPE DE TOMATE EN DES SAVINO 400 G",403],["3360920505564","CIDRE DOUX ARTISANAL NORMANDIE LA BRIQUE 75 CL",31],["3760119344286","VIN ROUGE BEAUJOLAIS NOUV SANS SULFITES 75 CL",186],["3580288082938","POIVRE NOIR GRAINS MOULIN BEDROS 42 G",47],["3580288082853","PATE A TARTINER BIO SANS HUILE DE PALME 350GR",35],["2600591000007","TRIO DE CAJOU GS AROMATISEES (RECETTE 2)",1],["3580288083331","HERBES DE PROVENCE LR FLACON BEDROS 15 G",28],["3580288083829","HUILE DE LIN BIO 25 CL",8],["3258831011345","MAYONNAISE PIMENT D'ESPELETTE M. RECORBET 180 GR",15],["3340180009941","VDF CHARDONNAY BOUCHARD AINE & FILS 75 CL",156],["3580288084727","PUR JUS FRUITS ROUGES 1L",24],["4260637450432","KOMBUCHA ORIGINAL BIO 75 CL",195],["3580288084314","BAIES ROSES MADAGASCAR FLACON BEDROS 18G",11],["3580288084338","CORIANDRE GRAINE FRANCE BEDROS FLACON 26 G",9],["3580288084659","CAJUN MELANGE D'EPICES POT PET 95 GR BÉDROS",37],["3580288084420","MELANGE SPEC COUSCOUS POT PET 80 GR BÉDROS",23],["3580288085915","FARINE BIO TYPE 45 FLEUR DU JURA 1KG",107],["8002333020290","GRESSINS 3 GRAINES STIRATINI 250G",87],["3185614101583","BRETZEL ORIGINAL BIO SACHET 150 G",35],["2600895000000","ARACHIDE BLANCHES G/SALEES CT 10X1 KG",2],["3580288086202","MELANGE BLE, LENTILLES, POIS CHICHE 400GR",15],["3580288086219","MELANGE BOULGOUR ET QUINOA 400 GR",19],["3540803257524","VIN ROUGE CAHORS AOP \" LE MALBEC DE CAHORS \" 75 CL",27],["3104690001747","CREME DE CASSIS DE DIJON 50CL",3],["3580288087698","BOISSON GAZEUSE BIO GOUT FRAISE 75 CL",34],["3770008133792","CHIPS DE CREVETTES 80G",24],["2608166000001","RECETTE OEIL GLOBULEUX VRAC",8],["3299514161032","PORC AU CARAMEL BOCAL 300 G",16],["3299514161049","PARMENTIER DE CANARD BOCAL 300 G",20],["3260260047246","PALET BRETAGNE LA TRINITAINE PAQUET 220G",37],["3338591000831","CREMANT DE BOURGOGNE AOC BRUT CAVE LUGNY 75 CL",5],["3277768869379","CHAMPAGNE BRUT DEVAUX GRANDE RESERVE ETUI 75 CL",1],["3580288089135","SEVE DE BOULEAU BIO 75 CL",13],["3760238694163","VIN ROSE AOP COSTIERE DE NIMES DIAMENTE 75CL",3],["3760045045363","GIN BIO TESSENDIER 42,5° 70CL",3],["3770009351461","BIERE BLANCHE COMBAWA NEPO 75CL",19],["3474341106276","BALLOTIN QUARTS D'ORANGE CHOCOLAT OKAKAO",14],["3580288091305","BEURRE DE CACAHUETE CREAMY 340 GR",39],["3107400022179","FERMENTS LACTIQUES X4 SACHETS 2G",6],["3018170450508","PETIT SALE AUX LENTILLES 1240G",8],["3614860001557","RHUM BLANC TRADITIONNEL 70CL",5],["4712928343768","MOCHI GATEAU MOU AUX ARACHIDES 210G",8],["3580288094115","SAUCE NACHO CHEESE 300G",5],["3580288094856","POIVRE NOIR MOULU FLACON BEDROS 44G",26],["3580288095556","BISCOTTES COMPLETES 300G",72],["3580288095549","SOUPE FROIDE TOMATE FETA OLIVE 48CL",3],["3580288095938","10 MINI PAINS BURGERS BRIOCHES 200G",13],["3479184960139","VIN BLANC IGP GARD VIOGNIER BIB 3L",7],["8018370013614","RISOTTO AUX CHAMPIGNONS NATURALMENTE 250 GR",28],["3580288094870","GINGEMBRE MOULU FLACON BEDROS 27 G",50],["8809455631843","KIMCHI 215G",14],["8809455631928","NOUILLE UDON INSTANTANEE SAVEUR SHOYU BOL 180 GR",3],["3580288096454","SAUCE ARRABBIATA SAVINO 190G",31],["3580288095709","SAUCE CURRY 350G",26],["3580288095693","SAUCE AIGRE DOUCE 350G",15],["3580288097208","ARACHIDE ENROBEE BARBECUE DOYPACK 200 GR",35],["5425001019120","SUCETTE FANTOME BOO CHOCOLAT LAIT ET BLANC 25G",20],["3760129924416","NONNETTE MIEL/ORANGE PAQUET 150 G",83],["3018170404334","GESIERS DE CANARD CONFITS 385G",5],["8002630106222","PANDORO TIRAMISU 750G",33],["2608304000009","BONBON BERRIES VRAC",0],["3580288099035","BRISURE DE RIZ PARFUME SAC 5KG CHAO AN",28],["5060229013729","THE CHAI PUKKA 20 SACHETS",8],["3580288099233","RIZ INCOLLABLE SACHET CUISSON GDF 4 X 125G",18],["3770009351096","BIERE NEPO DARKCINNO STOUT 44CL",21],["3580288101936","PENNE RICCE CONTI 500 GR",76],["3263620214067","MIEL DE MONTAGNE 250GR",5],["3395940562235","VIN ROUGE AOP HTES COTES NUITS BOURGOGNE 75CL",10],["3580288100731","DOYPACK MELANGE GOURMAND 220GR",6],["3580288102834","PISTACHE JUMBO GRILLEE 100GR APERO&CO",12],["3580288102797","ARACHIDE BLANCHE GS 120GR APERO&CO",13],["4792038701573","RENUTE THE NOIR RUSSIAN EARL GREY 20 PYRAMIDES",12],["3580288099592","GIROLLES PNE 185GR",25],["2600423000007","NOIX DE CAJOU BALI GS",9],["3580281898406","GRAINES DE CUMIN BEDROS FLACON 37 GR",9],["3580288100052","RATATOUILLE PROVENCALE LA CONSERVERIE FAM 520 GR",18],["3580288100687","GAUFRETTES COMTE ET POIVRE 50G",12],["3580288101103","POIVRE KAMPOT ROUGE MOULIN BEDROS 49GR",6],["3261570009238","BIERE BLONDE LA DIVINE 75CL",24],["3580288101387","PULPE DE TOMATE EN DES SAVINO 400G",244],["3760244111685","EAU MINERALE PETILLANTE VELLEMINFROY 50 CL",75],["3352260327609","VIN ROSE IGP ST GUILHEM ROSE DES PLAGES 75CL",17],["3580288103503","CONCENTRE A DILUER CITRON",14],["3580288103596","TAPENADE VERTE APERO&CO 115GR",32],["3527904430674","SAUCE PARMESAN TRUFFE 175 GR",3],["3527904430650","CARPACCIO DE TRUFFE D'ÉTÉ 40GR",9],["3580288105606","PATES SPAGHETTI SAVINO PASTA SANS GLUTEN 400 GR",12],["3422800000504","FARINE MULTI-CÉRÉALES PQT 1 KG PERIGORD FARINE",12],["3580288105323","CARVI GRAINES BEDROS FLACON 49G",5],["5901946202754","CORNICHONS EN TRANCHES VORTUMNUS 250GR",10],["3328480000455","FLORENTINS CHOC LAIT CARAMEL 100G",65],["4013700101201","PERE NOEL GUBOR CHOC LAIT 100G",6],["3580288106351","PATES FUSILLI COMPLET SAVINO PASTA 500 GR",65],["3580288106368","PATES PENNE RIGATE COMPLET SAVINO PASTA 500 GR",77],["3580288105101","SAUCE HOT SPICY 315 G",16],["8032529080036","STROZZAPRETI FIORILLO 500GR",4],["2608403000009","BONBON BALLS FRUITS VRAC",0],["3234780001378","VIN ROUGE RHONE IGP COLLINE RHODANIENNE SYRAH 75CL",17],["3580288113281","PFA 2026 - ASSIETTE DATTES FOURREES",7],["3103220064054","SEAU MAOAM HARIBO 690G",19],["3580288114691","PFA 2026 - CARRE BOIS FRUITS PATE D'AMANDE",5],["2600358000004","RECETTE TRIO D'OLIVES DENOYAUTEES",18],["2600361000008","RECETTE TRIO D'OLIVES ITALIENNES 2",9],["3760443050327","VIN ROUGE MEDOC AOC CHT CLAIR MOULIN 75CL",11],["8015312783222","SAUCE PIZZA ET PINSA 310 GR",78],["3580288107303","SOUPE CHORBA 73 CL",32],["3580288107532","MELANGE FALAFELS SACHET DECOUVERTE 30GR",1],["2600751000007","ROSE DES SABLES VRAC",6],["2600762000003","CROQUANT CACAHUETES CHOC LAIT STAND",6],["2609975000008","PETITE OLIVE KALAMATA ENTIERE GRECE 351/400",8],["3573470510067","BIERE BRUNE FRENCHY HOP 75CL",14],["3580288107747","CHOCOLAT NOIR 80% UGANDA MAISON MONTFEVE 100G",127],["6941843152058","NOUILLE UDON SACHET SAVEUR SOJA SESAME 320 GR",50],["8800279050018","SNACKS D'ALGUES NORI 4G",24],["8056732267077","VIN BLANC DOC PINOT GRIGIO 75 CL",1],["3580288108874","TABLETTE 100G CHOC NOIR 57% AMANDE ORANGE",76],["3173283492507","TAB CHOC LAIT CARAMEL 125G MAISON MONTFEVE",18],["3580288108102","HUILE D'OLIVE VIERGE UE 75CL",85],["3580288110754","GRAINE DE COURGE APERO&CO 400G",57],["3580288111034","TORTILLA CHIPS CHILI 200G",50],["3760302970278","VIN BLANC AOP COTES DE PROVENCE BERNE 75CL",29],["3113010138827","FOIE GRAS DE CANARD ENTIER A L'ANCIENNE 180G",6],["3580288106504","JUS ORANGE PET 1L",1],["3580288108584","PIMENT ROUGE DOUX BEDROS FLACON 40 GR",6],["3580288106405","PUR JUS POMME FRANCE CLARIFIE PET 1L",41],["8033406260848","PATES 500GR FIDANZATI GRAGNANO IGP",2],["8005829981037","CREME DE PISTACHE BOTTEGA 50CL",10],["0068270189009","SIROP D'ERABLE CITADELLE 250 GR",16],["3770035612079","TOCCHETTI OIGNON 250G",7],["8411547214317","EAU MINERALE SOLAN DE CABRAS 50CL",133],["3580288106443","PUR JUS MULTI FRUITS PET 1L",10],["3580288109765","CACAO POUDRE 32% 450G",8],["2608240000002","BALLS HALLOWEEN VRAC",0],["3760127536024","PUNCH AU RHUM MANGUE PASSION LES ARRANGES",3],["2600428000002","PIGNON KOREANSIS 2.5KG",12]];
