import React, { useState, useEffect, useMemo } from 'react';
import { initializeApp } from 'firebase/app';
import {
  getAuth,
  signInAnonymously,
  signInWithCustomToken,
  onAuthStateChanged,
  signOut
} from 'firebase/auth';
import {
  getFirestore,
  collection,
  doc,
  setDoc,
  deleteDoc,
  onSnapshot,
  writeBatch
} from 'firebase/firestore';
import {
  Heart,
  Clock,
  MapPin,
  Sparkles,
  Check,
  X,
  Users,
  Lock,
  Download,
  RefreshCw,
  Search,
  AlertTriangle,
  Edit3,
  Trash2,
  ExternalLink,
  Copy,
  CheckCircle2,
  ShieldCheck,
  Settings,
  FileSpreadsheet,
  BarChart3,
  Phone,
  Send,
  ArrowRight,
  LogOut,
  Database,
  Church,
  Wine,
  MessageCircle
} from 'lucide-react';

// ============================================================================
// 1. INICIALIZACIÓN SEGURA DE FIREBASE (CON FALLBACK EN MEMORIA SI NO HAY CONFIG)
// ============================================================================
const appId = typeof __app_id !== 'undefined' ? __app_id : 'boda-digital-invitacion-v1';

let firebaseServices = {
  app: null,
  auth: null,
  db: null,
  isConfigured: false
};

try {
  if (typeof __firebase_config !== 'undefined' && __firebase_config) {
    const parsedConfig =
      typeof __firebase_config === 'string' ? JSON.parse(__firebase_config) : __firebase_config;
    if (parsedConfig && parsedConfig.apiKey) {
      const appInstance = initializeApp(parsedConfig);
      firebaseServices = {
        app: appInstance,
        auth: getAuth(appInstance),
        db: getFirestore(appInstance),
        isConfigured: true
      };
    }
  }
} catch (err) {
  console.warn('Firebase no configurado en este entorno; usando almacenamiento local en sesión.', err);
}

const { auth, db, isConfigured: isFirebaseReady } = firebaseServices;

// ============================================================================
// 2. DATOS INICIALES DE LA BODA (TOTALMENTE EDITABLES DESDE EL PANEL ADMIN)
// ============================================================================
const DEFAULT_WEDDING_CONFIG = {
  coupleNames: "Elena & Marcos",
  weddingDate: "2026-09-19T17:30:00",
  dateDisplay: "Sábado, 19 de Septiembre de 2026",
  heroQuote: "Hay momentos que merecen ser compartidos. ¡Nos casamos y queremos celebrarlo contigo!",
  heroImage:
    "https://images.unsplash.com/photo-1519741497674-611481863552?auto=format&fit=crop&w=1600&q=85",
  introText:
    "Con mucha ilusión queremos compartir contigo el día en que uniremos nuestras vidas. Aquí tienes los lugares de encuentro y todos los detalles para confirmar tu asistencia.",
  // Ubicación 1: Ceremonia / Iglesia
  churchTitle: "Ceremonia Religiosa",
  churchName: "Parroquia de Santa María del Valle",
  churchTime: "17:30",
  churchAddress: "Plaza de la Iglesia, 1, 28250 Torrelodones, Madrid",
  churchMapsUrl:
    "https://www.google.com/maps/search/?api=1&query=Parroquia+Torrelodones+Madrid",
  churchMapsEmbedUrl:
    "https://www.openstreetmap.org/export/embed.html?bbox=-3.9400%2C40.5700%2C-3.9200%2C40.5820&layer=mapnik&marker=40.5760%2C-3.9300",
  // Ubicación 2: Celebración / Finca
  venueTitle: "Celebración y Banquete",
  venueName: "Finca Los Olivos del Valle",
  venueTime: "19:00",
  venueAddress: "Camino de la Sierra, Km 14, 28250 Torrelodones, Madrid",
  venueMapsUrl:
    "https://www.google.com/maps/search/?api=1&query=Finca+Los+Olivos+Torrelodones+Madrid",
  venueMapsEmbedUrl:
    "https://www.openstreetmap.org/export/embed.html?bbox=-3.9500%2C40.5600%2C-3.9100%2C40.5900&layer=mapnik&marker=40.5765%2C-3.9292",
  // Aviso boda solo adultos
  adultsOnlyTitle: "Boda solo para adultos",
  adultsOnlyMessage:
    "Con mucho cariño, hemos decidido que este sea un encuentro exclusivo para adultos. Esperamos que podáis acompañarnos y disfrutar de la celebración con nosotros.",
  // Teléfonos de contacto y plazo
  rsvpDeadline: "15 de Agosto de 2026",
  contactName1: "Elena",
  contactPhone1: "+34 612 345 678",
  contactName2: "Marcos",
  contactPhone2: "+34 698 765 432",
  contactEmail: "boda.elenaymarcos@ejemplo.es",
  // Credenciales de acceso al portal privado de los novios
  adminUser: "novios2026",
  adminPass: "amor2026",
  // Sincronización automática con Google Sheets
  googleSheetsWebhookUrl: "",
  lastSheetsSync: ""
};

// Script listo para pegar en Google Sheets -> Extensiones -> Apps Script
const GOOGLE_APPS_SCRIPT_CODE = `// Pega este código en tu Google Sheet -> Extensiones -> Apps Script -> Guardar e Implementar como Aplicación Web (Acceso: Cualquier persona)
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var guests = data.guests || [];
    var nowStr = new Date().toLocaleString("es-ES");

    // 1. HOJA 1: RESUMEN GENERAL
    var s1 = getOrCreateSheet(ss, "RESUMEN GENERAL");
    s1.clear();
    var attending = guests.filter(function(g) { return g.attending === true; });
    var notAttending = guests.filter(function(g) { return g.attending === false; });
    var companions = guests.filter(function(g) { return !g.isPrimary && g.attending === true; });
    var withDiet = attending.filter(function(g) {
      return g.hasAllergy || g.hasIntolerance || (g.dietType && g.dietType !== "Ninguna") || g.specialDietaryNeeds;
    });

    s1.appendRow(["MÉTRICA DE LA BODA", "VALOR", "ACTUALIZACIÓN"]);
    s1.appendRow(["Total de invitados registrados", guests.length, nowStr]);
    s1.appendRow(["Total personas que asistirán", attending.length, ""]);
    s1.appendRow(["Total personas que no asistirán", notAttending.length, ""]);
    s1.appendRow(["Total acompañantes asistentes", companions.length, ""]);
    s1.appendRow(["Personas con alergias / dieta especial", withDiet.length, ""]);

    // 2. HOJA 2: LISTA DE INVITADOS
    var s2 = getOrCreateSheet(ss, "LISTA DE INVITADOS");
    s2.clear();
    s2.appendRow(["Nombre", "Apellidos", "Teléfono", "Correo Electrónico", "Estado", "Grupo / Familia", "Rol", "Nº Acompañantes", "Código", "Fecha Registro", "Última Modificación"]);
    guests.forEach(function(g) {
      s2.appendRow([
        g.firstName, g.lastName, g.phone || "-", g.email || "-",
        g.attending ? "Asiste" : "No asiste",
        g.groupName || "-", g.isPrimary ? "Titular" : "Acompañante",
        g.isPrimary ? (g.companionsCount || 0) : 0,
        g.editCode, g.createdAt, g.updatedAt
      ]);
    });

    // 3. HOJA 3: ALERGIAS E INTOLERANCIAS
    var s3 = getOrCreateSheet(ss, "ALERGIAS E INTOLERANCIAS");
    s3.clear();
    s3.appendRow(["Nombre Completo", "Estado", "Alergias", "Intolerancias", "Tipo Alimentación", "Otras Necesidades", "Grupo / Familia"]);
    guests.forEach(function(g) {
      if (g.attending) {
        s3.appendRow([
          g.firstName + " " + g.lastName,
          "Asiste",
          g.hasAllergy ? (g.allergiesDetail || "Sí") : "No",
          g.hasIntolerance ? (g.intolerancesDetail || "Sí") : "No",
          g.dietType === "Otra" ? (g.dietOtherDetail || "Otra") : (g.dietType || "Ninguna"),
          g.specialDietaryNeeds || "-",
          g.groupName || "-"
        ]);
      }
    });

    // 4. HOJA 4: DETALLES DE ASISTENCIA
    var s4 = getOrCreateSheet(ss, "DETALLES DE ASISTENCIA");
    s4.clear();
    s4.appendRow(["Nombre Completo", "Rol", "Grupo", "Confirmación", "Código Edición", "Última Actualización"]);
    guests.forEach(function(g) {
      s4.appendRow([
        g.firstName + " " + g.lastName,
        g.isPrimary ? "Titular" : "Acompañante",
        g.groupName || "-",
        g.attending ? "Sí, allí estaré" : "No podré asistir",
        g.editCode,
        g.updatedAt
      ]);
    });

    // 5. HOJA 5: DEDICATORIAS Y OBSERVACIONES
    var s5 = getOrCreateSheet(ss, "DEDICATORIAS Y OBSERVACIONES");
    s5.clear();
    s5.appendRow(["Nombre Invitado", "Estado", "Dedicatoria", "Observaciones Alimentarias"]);
    guests.forEach(function(g) {
      if (g.isPrimary) {
        s5.appendRow([
          g.firstName + " " + g.lastName,
          g.attending ? "Asiste" : "No asiste",
          g.dedication || "-",
          g.specialDietaryNeeds || "-"
        ]);
      }
    });

    return ContentService.createTextOutput(JSON.stringify({ status: "ok", count: guests.length }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}`;

// ============================================================================
// 3. ADORNOS BOTÁNICOS VECTORIALES DISCRETOS
// ============================================================================
function BotanicalCorner({ className = "w-40 h-40" }) {
  return (
    <svg
      viewBox="0 0 200 200"
      fill="none"
      xmlns="http://www.w3.org/2000/svg"
      className={className}
      aria-hidden="true"
    >
      <path
        d="M12 188C24 122 66 64 134 26C154 15 174 10 190 8"
        stroke="#6B7B5E"
        strokeWidth="1.4"
        strokeLinecap="round"
        opacity="0.42"
      />
      <path
        d="M46 130C34 114 34 94 48 82C60 94 58 114 46 130Z"
        fill="#6B7B5E"
        fillOpacity="0.16"
        stroke="#6B7B5E"
        strokeWidth="1"
        opacity="0.55"
      />
      <path
        d="M78 82C66 66 68 46 82 36C94 48 92 68 78 82Z"
        fill="#6B7B5E"
        fillOpacity="0.16"
        stroke="#6B7B5E"
        strokeWidth="1"
        opacity="0.55"
      />
      <path
        d="M96 92C112 96 128 88 136 74C120 72 106 78 96 92Z"
        fill="#C5A46D"
        fillOpacity="0.22"
        stroke="#C5A46D"
        strokeWidth="1"
        opacity="0.65"
      />
      <circle cx="152" cy="24" r="3" fill="#C5A46D" opacity="0.6" />
      <circle cx="24" cy="156" r="2.5" fill="#6B7B5E" opacity="0.5" />
    </svg>
  );
}

function BotanicalDivider() {
  return (
    <div className="flex items-center justify-center gap-3 my-4" aria-hidden="true">
      <span className="h-px w-14 bg-[#C5A46D]/50" />
      <svg width="20" height="20" viewBox="0 0 24 24" fill="none">
        <path
          d="M12 3C14.5 7.5 14.5 16.5 12 21C9.5 16.5 9.5 7.5 12 3Z"
          fill="#6B7B5E"
          fillOpacity="0.22"
          stroke="#6B7B5E"
          strokeWidth="1.2"
        />
        <circle cx="12" cy="12" r="2" fill="#C5A46D" />
      </svg>
      <span className="h-px w-14 bg-[#C5A46D]/50" />
    </div>
  );
}

// ============================================================================
// 4. FUNCIONES AUXILIARES DE FORMATO Y CUESTIONARIO ALIMENTARIO INDIVIDUAL
// ============================================================================
function generateEditCode(firstName = "INV") {
  const cleanPrefix =
    firstName
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-zA-Z]/g, "")
      .toUpperCase()
      .slice(0, 4) || "BODA";
  const randomDigits = Math.floor(1000 + Math.random() * 9000);
  return `${cleanPrefix}-${randomDigits}`;
}

function formatDateTimeES(isoString) {
  if (!isoString) return "-";
  try {
    const d = new Date(isoString);
    if (isNaN(d.getTime())) return isoString;
    return d.toLocaleString("es-ES", {
      day: "2-digit",
      month: "2-digit",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit"
    });
  } catch {
    return isoString;
  }
}

function createEmptyDietary() {
  return {
    hasAllergy: false,
    allergiesDetail: "",
    hasIntolerance: false,
    intolerancesDetail: "",
    dietType: "Ninguna",
    dietOtherDetail: "",
    specialDietaryNeeds: ""
  };
}

/**
 * Cuestionario individual de alergias, intolerancias y alimentación.
 * Se reutiliza por separado para el invitado principal y para cada acompañante.
 */
function DietarySubForm({ personLabel, dietary, onChange }) {
  return (
    <div className="space-y-4 bg-[#FFFDF9] p-4 sm:p-5 rounded-2xl border border-[#C5A46D]/25">
      <p className="text-xs font-bold uppercase tracking-wider text-[#6B7B5E]">
        Preferencias alimentarias de: {personLabel}
      </p>

      {/* 1. Alergia alimentaria */}
      <div className="space-y-2">
        <label className="block text-xs font-semibold text-[#2C2C2A]">
          ¿Tienes alguna alergia alimentaria? *
        </label>
        <div className="flex gap-3">
          {[
            { val: false, label: "No" },
            { val: true, label: "Sí" }
          ].map((opt) => (
            <button
              type="button"
              key={String(opt.val)}
              onClick={() =>
                onChange({
                  ...dietary,
                  hasAllergy: opt.val,
                  allergiesDetail: opt.val ? dietary.allergiesDetail : ""
                })
              }
              className={`px-4 py-2 rounded-xl text-xs font-semibold border transition-all ${
                dietary.hasAllergy === opt.val
                  ? 'bg-[#6B7B5E] text-white border-[#6B7B5E]'
                  : 'bg-[#FAF8F5] text-[#5C5B57] border-[#C5A46D]/30'
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>
        {dietary.hasAllergy && (
          <div className="pt-1">
            <label className="block text-xs font-medium text-red-800 mb-1">
              Especifica cuáles son las alergias (puedes indicar varias) *
            </label>
            <input
              type="text"
              required
              value={dietary.allergiesDetail}
              onChange={(e) => onChange({ ...dietary, allergiesDetail: e.target.value })}
              placeholder="Ej. Frutos secos, marisco, huevo, cacahuete..."
              className="w-full px-3.5 py-2.5 rounded-xl bg-red-50/40 border border-red-300 focus:outline-none focus:border-red-500 text-xs sm:text-sm"
            />
          </div>
        )}
      </div>

      {/* 2. Intolerancia alimentaria */}
      <div className="space-y-2">
        <label className="block text-xs font-semibold text-[#2C2C2A]">
          ¿Tienes alguna intolerancia alimentaria? *
        </label>
        <div className="flex gap-3">
          {[
            { val: false, label: "No" },
            { val: true, label: "Sí" }
          ].map((opt) => (
            <button
              type="button"
              key={String(opt.val)}
              onClick={() =>
                onChange({
                  ...dietary,
                  hasIntolerance: opt.val,
                  intolerancesDetail: opt.val ? dietary.intolerancesDetail : ""
                })
              }
              className={`px-4 py-2 rounded-xl text-xs font-semibold border transition-all ${
                dietary.hasIntolerance === opt.val
                  ? 'bg-[#6B7B5E] text-white border-[#6B7B5E]'
                  : 'bg-[#FAF8F5] text-[#5C5B57] border-[#C5A46D]/30'
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>
        {dietary.hasIntolerance && (
          <div className="pt-1">
            <label className="block text-xs font-medium text-amber-900 mb-1">
              Especifica cuáles son las intolerancias *
            </label>
            <input
              type="text"
              required
              value={dietary.intolerancesDetail}
              onChange={(e) => onChange({ ...dietary, intolerancesDetail: e.target.value })}
              placeholder="Ej. Lactosa, fructosa, gluten..."
              className="w-full px-3.5 py-2.5 rounded-xl bg-amber-50/40 border border-amber-300 focus:outline-none focus:border-amber-500 text-xs sm:text-sm"
            />
          </div>
        )}
      </div>

      {/* 3. Tipo de alimentación especial */}
      <div className="space-y-2">
        <label className="block text-xs font-semibold text-[#2C2C2A]">
          ¿Sigues algún tipo de alimentación especial?
        </label>
        <div className="grid grid-cols-2 sm:grid-cols-3 gap-2">
          {["Ninguna", "Vegetariana", "Vegana", "Sin gluten", "Sin lactosa", "Otra"].map(
            (type) => (
              <button
                type="button"
                key={type}
                onClick={() =>
                  onChange({
                    ...dietary,
                    dietType: type,
                    dietOtherDetail: type === "Otra" ? dietary.dietOtherDetail : ""
                  })
                }
                className={`px-3 py-2 rounded-xl text-xs font-medium border text-left transition-all ${
                  dietary.dietType === type
                    ? 'bg-[#6B7B5E] text-white border-[#6B7B5E]'
                    : 'bg-[#FAF8F5] text-[#5C5B57] border-[#C5A46D]/30 hover:bg-[#F2ECE4]'
                }`}
              >
                {type}
              </button>
            )
          )}
        </div>
        {dietary.dietType === "Otra" && (
          <div className="pt-1">
            <label className="block text-xs font-medium text-[#5C5B57] mb-1">
              Especifica el tipo de alimentación *
            </label>
            <input
              type="text"
              required
              value={dietary.dietOtherDetail}
              onChange={(e) => onChange({ ...dietary, dietOtherDetail: e.target.value })}
              placeholder="Indica el tipo de dieta..."
              className="w-full px-3.5 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/40 text-xs sm:text-sm"
            />
          </div>
        )}
      </div>

      {/* 4. Otras necesidades alimentarias */}
      <div>
        <label className="block text-xs font-semibold text-[#2C2C2A] mb-1">
          ¿Hay alguna otra necesidad alimentaria que debamos conocer?
        </label>
        <input
          type="text"
          value={dietary.specialDietaryNeeds}
          onChange={(e) => onChange({ ...dietary, specialDietaryNeeds: e.target.value })}
          placeholder="Observaciones adicionales sobre el menú (opcional)"
          className="w-full px-3.5 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-xs sm:text-sm"
        />
      </div>
    </div>
  );
}

// ============================================================================
// 5. COMPONENTE PRINCIPAL DE LA APLICACIÓN
// ============================================================================
export function App() {
  const [user, setUser] = useState(null);
  const [config, setConfig] = useState(DEFAULT_WEDDING_CONFIG);
  const [guests, setGuests] = useState([]);
  const [isLoadingData, setIsLoadingData] = useState(true);

  // Estados de modales y panel privado
  const [activeModal, setActiveModal] = useState(null); // 'rsvp' | 'editLookup' | 'privacy' | 'adminLogin'
  const [isAdminAuthenticated, setIsAdminAuthenticated] = useState(false);
  const [showAdminPanel, setShowAdminPanel] = useState(false);

  // Notificación tipo toast (sin alert/confirm)
  const [toast, setToast] = useState(null);
  const showToast = (message, type = "success") => {
    setToast({ message, type });
    setTimeout(() => setToast(null), 4500);
  };

  // Cuenta atrás en tiempo real
  const [timeLeft, setTimeLeft] = useState({
    days: 0,
    hours: 0,
    minutes: 0,
    seconds: 0,
    isPast: false
  });

  // Autenticación y suscripción en tiempo real a Firestore (o fallback local)
  useEffect(() => {
    if (!isFirebaseReady || !auth || !db) {
      setUser({ uid: "local-session-user", isAnonymous: true });
      setIsLoadingData(false);
      return;
    }

    let unsubscribeAuth = () => {};
    const initAuth = async () => {
      try {
        if (typeof __initial_auth_token !== "undefined" && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (err) {
        console.error("Error de autenticación:", err);
        setUser({ uid: "local-fallback-user", isAnonymous: true });
        setIsLoadingData(false);
      }
      unsubscribeAuth = onAuthStateChanged(auth, (currentUser) => {
        if (currentUser) {
          setUser(currentUser);
        }
      });
    };

    initAuth();
    return () => unsubscribeAuth();
  }, []);

  useEffect(() => {
    if (!user) return;
    if (!isFirebaseReady || !db) {
      setIsLoadingData(false);
      return;
    }

    const configDocRef = doc(db, "artifacts", appId, "public", "data", "config", "main");
    const guestsColRef = collection(db, "artifacts", appId, "public", "data", "guests");

    const unsubConfig = onSnapshot(
      configDocRef,
      (snap) => {
        if (snap.exists()) {
          setConfig((prev) => ({ ...prev, ...snap.data() }));
        }
      },
      (err) => {
        console.warn("Error leyendo configuración:", err);
      }
    );

    const unsubGuests = onSnapshot(
      guestsColRef,
      (snapshot) => {
        const list = [];
        snapshot.forEach((docSnap) => {
          list.push({ id: docSnap.id, ...docSnap.data() });
        });
        list.sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
        setGuests(list);
        setIsLoadingData(false);
      },
      (err) => {
        console.warn("Error leyendo invitados:", err);
        setIsLoadingData(false);
      }
    );

    return () => {
      unsubConfig();
      unsubGuests();
    };
  }, [user]);

  // Cuenta atrás automática cada segundo
  useEffect(() => {
    const updateCountdown = () => {
      const target = new Date(config.weddingDate).getTime();
      const now = Date.now();
      const diff = target - now;

      if (isNaN(target) || diff <= 0) {
        setTimeLeft({ days: 0, hours: 0, minutes: 0, seconds: 0, isPast: true });
        return;
      }

      setTimeLeft({
        days: Math.floor(diff / (1000 * 60 * 60 * 24)),
        hours: Math.floor((diff / (1000 * 60 * 60)) % 24),
        minutes: Math.floor((diff / (1000 * 60)) % 60),
        seconds: Math.floor((diff / 1000) % 60),
        isPast: false
      });
    };

    updateCountdown();
    const timer = setInterval(updateCountdown, 1000);
    return () => clearInterval(timer);
  }, [config.weddingDate]);

  // Sincronización automática con Google Sheets vía Webhook (Apps Script)
  const syncWithGoogleSheets = async (currentGuestsList, silent = false) => {
    const webhookUrl = (config.googleSheetsWebhookUrl || "").trim();
    const syncTime = new Date().toISOString();

    if (!webhookUrl) {
      if (!silent) {
        showToast(
          "Datos actualizados en la base de datos. Configura la URL de Google Sheets para envío automático externo.",
          "info"
        );
      }
      return;
    }

    try {
      await fetch(webhookUrl, {
        method: "POST",
        mode: "no-cors",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          appId,
          coupleNames: config.coupleNames,
          syncedAt: syncTime,
          guests: currentGuestsList
        })
      });

      const updatedConfig = { ...config, lastSheetsSync: syncTime };
      setConfig(updatedConfig);
      if (isFirebaseReady && db && user) {
        await setDoc(
          doc(db, "artifacts", appId, "public", "data", "config", "main"),
          { lastSheetsSync: syncTime },
          { merge: true }
        );
      }

      if (!silent) {
        showToast("Google Sheets sincronizado automáticamente.", "success");
      }
    } catch (err) {
      console.error("Error sincronizando con Google Sheets:", err);
      if (!silent) {
        showToast("No se pudo conectar con Google Sheets. Revisa la URL del script.", "error");
      }
    }
  };

  // Estado del formulario RSVP
  const initialRsvpState = {
    groupId: null,
    editCode: "",
    createdAt: null,
    firstName: "",
    lastName: "",
    email: "",
    phone: "",
    attending: true,
    hasCompanions: false,
    companions: [],
    primaryDietary: createEmptyDietary(),
    dedication: "",
    gdprAccepted: false
  };

  const [rsvpForm, setRsvpForm] = useState(initialRsvpState);
  const [rsvpSubmitting, setRsvpSubmitting] = useState(false);
  const [rsvpCompletedResult, setRsvpCompletedResult] = useState(null);
  const [lookupCodeInput, setLookupCodeInput] = useState("");
  const [lookupError, setLookupError] = useState("");

  const openNewRsvp = () => {
    setRsvpForm(initialRsvpState);
    setRsvpCompletedResult(null);
    setActiveModal("rsvp");
  };

  const handleLoadGroupByCode = (codeToSearch) => {
    const cleanCode = (codeToSearch || lookupCodeInput).trim().toUpperCase();
    if (!cleanCode) {
      setLookupError("Introduce tu código de confirmación (ej. ELEN-1234).");
      return;
    }

    const groupMembers = guests.filter((g) => (g.editCode || "").toUpperCase() === cleanCode);
    if (groupMembers.length === 0) {
      setLookupError("No se encontró ninguna confirmación con ese código.");
      return;
    }

    const primary = groupMembers.find((g) => g.isPrimary) || groupMembers[0];
    const comps = groupMembers.filter((g) => !g.isPrimary);

    setRsvpForm({
      groupId: primary.groupId,
      editCode: primary.editCode,
      createdAt: primary.createdAt,
      firstName: primary.firstName || "",
      lastName: primary.lastName || "",
      email: primary.email || "",
      phone: primary.phone || "",
      attending: Boolean(primary.attending),
      hasCompanions: comps.length > 0,
      companions: comps.map((c, i) => ({
        id: c.id || `comp-${i}`,
        firstName: c.firstName || "",
        lastName: c.lastName || "",
        hasAllergy: Boolean(c.hasAllergy),
        allergiesDetail: c.allergiesDetail || "",
        hasIntolerance: Boolean(c.hasIntolerance),
        intolerancesDetail: c.intolerancesDetail || "",
        dietType: c.dietType || "Ninguna",
        dietOtherDetail: c.dietOtherDetail || "",
        specialDietaryNeeds: c.specialDietaryNeeds || ""
      })),
      primaryDietary: {
        hasAllergy: Boolean(primary.hasAllergy),
        allergiesDetail: primary.allergiesDetail || "",
        hasIntolerance: Boolean(primary.hasIntolerance),
        intolerancesDetail: primary.intolerancesDetail || "",
        dietType: primary.dietType || "Ninguna",
        dietOtherDetail: primary.dietOtherDetail || "",
        specialDietaryNeeds: primary.specialDietaryNeeds || ""
      },
      dedication: primary.dedication || "",
      gdprAccepted: true
    });

    setLookupError("");
    setRsvpCompletedResult(null);
    setActiveModal("rsvp");
    showToast(`Confirmación de ${primary.firstName} cargada para modificar.`, "info");
  };

  const handleCompanionCountChange = (newCount) => {
    const count = Math.max(0, Math.min(8, Number(newCount) || 0));
    setRsvpForm((prev) => {
      const current = [...prev.companions];
      if (count > current.length) {
        for (let i = current.length; i < count; i++) {
          current.push({
            id: `comp-${Date.now()}-${i}`,
            firstName: "",
            lastName: "",
            ...createEmptyDietary()
          });
        }
      } else {
        current.length = count;
      }
      return {
        ...prev,
        hasCompanions: count > 0,
        companions: current
      };
    });
  };

  const handleRsvpSubmit = async (e) => {
    e.preventDefault();
    if (!rsvpForm.firstName.trim() || !rsvpForm.lastName.trim()) {
      showToast("Por favor, indica tu nombre y apellidos.", "error");
      return;
    }
    if (!rsvpForm.gdprAccepted) {
      showToast("Debes aceptar la política de privacidad para continuar.", "error");
      return;
    }

    setRsvpSubmitting(true);
    try {
      const nowIso = new Date().toISOString();
      const isEditing = Boolean(rsvpForm.groupId);
      const groupId = rsvpForm.groupId || `grp_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
      const editCode = rsvpForm.editCode || generateEditCode(rsvpForm.firstName);
      const createdAt = rsvpForm.createdAt || nowIso;
      const groupName = `Familia ${rsvpForm.lastName.trim()}`;
      const activeCompanions = rsvpForm.attending ? rsvpForm.companions : [];

      const primaryRecord = {
        id: `${groupId}_primary`,
        groupId,
        editCode,
        isPrimary: true,
        groupName,
        firstName: rsvpForm.firstName.trim(),
        lastName: rsvpForm.lastName.trim(),
        email: rsvpForm.email.trim(),
        phone: rsvpForm.phone.trim(),
        attending: Boolean(rsvpForm.attending),
        companionsCount: activeCompanions.length,
        hasAllergy: rsvpForm.attending ? Boolean(rsvpForm.primaryDietary.hasAllergy) : false,
        allergiesDetail:
          rsvpForm.attending && rsvpForm.primaryDietary.hasAllergy
            ? rsvpForm.primaryDietary.allergiesDetail.trim()
            : "",
        hasIntolerance: rsvpForm.attending ? Boolean(rsvpForm.primaryDietary.hasIntolerance) : false,
        intolerancesDetail:
          rsvpForm.attending && rsvpForm.primaryDietary.hasIntolerance
            ? rsvpForm.primaryDietary.intolerancesDetail.trim()
            : "",
        dietType: rsvpForm.attending ? rsvpForm.primaryDietary.dietType : "Ninguna",
        dietOtherDetail:
          rsvpForm.attending && rsvpForm.primaryDietary.dietType === "Otra"
            ? rsvpForm.primaryDietary.dietOtherDetail.trim()
            : "",
        specialDietaryNeeds: rsvpForm.attending
          ? rsvpForm.primaryDietary.specialDietaryNeeds.trim()
          : "",
        dedication: rsvpForm.dedication.trim(),
        createdAt,
        updatedAt: nowIso
      };

      const newRecordsList = [primaryRecord];
      activeCompanions.forEach((comp, idx) => {
        newRecordsList.push({
          id: `${groupId}_comp_${idx}`,
          groupId,
          editCode,
          isPrimary: false,
          groupName,
          firstName: comp.firstName.trim(),
          lastName: comp.lastName.trim(),
          email: "",
          phone: "",
          attending: true,
          companionsCount: 0,
          hasAllergy: Boolean(comp.hasAllergy),
          allergiesDetail: comp.hasAllergy ? comp.allergiesDetail.trim() : "",
          hasIntolerance: Boolean(comp.hasIntolerance),
          intolerancesDetail: comp.hasIntolerance ? comp.intolerancesDetail.trim() : "",
          dietType: comp.dietType || "Ninguna",
          dietOtherDetail: comp.dietType === "Otra" ? comp.dietOtherDetail.trim() : "",
          specialDietaryNeeds: comp.specialDietaryNeeds.trim(),
          dedication: "",
          createdAt,
          updatedAt: nowIso
        });
      });

      const previousGroupDocs = guests.filter((g) => g.groupId === groupId);

      if (isFirebaseReady && db && user) {
        const batch = writeBatch(db);
        const guestsColRef = collection(db, "artifacts", appId, "public", "data", "guests");
        previousGroupDocs.forEach((oldDoc) => {
          batch.delete(doc(guestsColRef, oldDoc.id));
        });
        newRecordsList.forEach((rec) => {
          batch.set(doc(guestsColRef, rec.id), rec);
        });
        await batch.commit();
      }

      const updatedAllGuests = [
        ...guests.filter((g) => g.groupId !== groupId),
        ...newRecordsList
      ];
      setGuests(updatedAllGuests);

      await syncWithGoogleSheets(updatedAllGuests, true);

      setRsvpCompletedResult({
        attending: Boolean(rsvpForm.attending),
        editCode,
        fullName: `${rsvpForm.firstName.trim()} ${rsvpForm.lastName.trim()}`,
        totalPeople: rsvpForm.attending ? newRecordsList.length : 1,
        isUpdate: isEditing
      });

      showToast(
        isEditing
          ? "Tu confirmación se ha actualizado sin duplicados."
          : "¡Confirmación registrada con éxito!",
        "success"
      );
    } catch (err) {
      console.error("Error guardando RSVP:", err);
      showToast("Hubo un error al guardar la respuesta. Inténtalo de nuevo.", "error");
    } finally {
      setRsvpSubmitting(false);
    }
  };

  // Login de administrador (sin mostrar credenciales en ningún lugar público)
  const [loginForm, setLoginForm] = useState({ username: "", password: "" });
  const [loginError, setLoginError] = useState("");

  const handleAdminLogin = async (e) => {
    e.preventDefault();
    if (
      loginForm.username.trim() === config.adminUser &&
      loginForm.password === config.adminPass
    ) {
      if (isFirebaseReady && auth && !auth.currentUser) {
        try {
          await signInAnonymously(auth);
        } catch (err) {
          console.error(err);
        }
      }
      setIsAdminAuthenticated(true);
      setShowAdminPanel(true);
      setActiveModal(null);
      setLoginError("");
      showToast("Bienvenido al panel privado de los novios.", "success");
    } else {
      setLoginError("Usuario o contraseña incorrectos.");
    }
  };

  const handleAdminLogout = async () => {
    setIsAdminAuthenticated(false);
    setShowAdminPanel(false);
    if (isFirebaseReady && auth) {
      try {
        await signOut(auth);
      } catch {
        // Ignorar si ya es sesión anónima
      }
    }
    showToast("Sesión cerrada.", "info");
  };

  const handleSaveConfig = async (newConfig) => {
    try {
      setConfig(newConfig);
      if (isFirebaseReady && db && user) {
        await setDoc(
          doc(db, "artifacts", appId, "public", "data", "config", "main"),
          newConfig,
          { merge: true }
        );
      }
      showToast("Configuración de la boda guardada correctamente.", "success");
    } catch (err) {
      console.error(err);
      showToast("Error al guardar la configuración.", "error");
    }
  };

  const handleDeleteGuest = async (guestId) => {
    try {
      if (isFirebaseReady && db && user) {
        await deleteDoc(doc(db, "artifacts", appId, "public", "data", "guests", guestId));
      }
      const remaining = guests.filter((g) => g.id !== guestId);
      setGuests(remaining);
      await syncWithGoogleSheets(remaining, true);
      showToast("Registro eliminado.", "info");
    } catch (err) {
      console.error(err);
      showToast("No se pudo eliminar el registro.", "error");
    }
  };

  const handleLoadSampleGuests = async () => {
    const now = new Date().toISOString();
    const samples = [
      {
        id: "sample_g1_primary",
        groupId: "sample_g1",
        editCode: "LAUR-1024",
        isPrimary: true,
        groupName: "Familia Gómez",
        firstName: "Laura",
        lastName: "Gómez Ruiz",
        email: "laura.gomez@ejemplo.es",
        phone: "+34 611 222 333",
        attending: true,
        companionsCount: 1,
        hasAllergy: true,
        allergiesDetail: "Frutos secos",
        hasIntolerance: false,
        intolerancesDetail: "",
        dietType: "Ninguna",
        dietOtherDetail: "",
        specialDietaryNeeds: "Evitar trazas de nuez",
        dedication: "¡Qué alegría más inmensa! Allí estaremos celebrando vuestro amor.",
        createdAt: now,
        updatedAt: now
      },
      {
        id: "sample_g1_comp_0",
        groupId: "sample_g1",
        editCode: "LAUR-1024",
        isPrimary: false,
        groupName: "Familia Gómez",
        firstName: "Carlos",
        lastName: "Méndez Soto",
        email: "",
        phone: "",
        attending: true,
        companionsCount: 0,
        hasAllergy: false,
        allergiesDetail: "",
        hasIntolerance: true,
        intolerancesDetail: "Lactosa",
        dietType: "Sin lactosa",
        dietOtherDetail: "",
        specialDietaryNeeds: "",
        dedication: "",
        createdAt: now,
        updatedAt: now
      },
      {
        id: "sample_g2_primary",
        groupId: "sample_g2",
        editCode: "SOFI-2048",
        isPrimary: true,
        groupName: "Familia Navarro",
        firstName: "Sofía",
        lastName: "Navarro Gil",
        email: "sofia.navarro@ejemplo.es",
        phone: "+34 644 555 666",
        attending: true,
        companionsCount: 0,
        hasAllergy: false,
        allergiesDetail: "",
        hasIntolerance: false,
        intolerancesDetail: "",
        dietType: "Vegetariana",
        dietOtherDetail: "",
        specialDietaryNeeds: "",
        dedication: "¡Os quiero muchísimo pareja!",
        createdAt: now,
        updatedAt: now
      },
      {
        id: "sample_g3_primary",
        groupId: "sample_g3",
        editCode: "JAVI-3090",
        isPrimary: true,
        groupName: "Familia Ortega",
        firstName: "Javier",
        lastName: "Ortega León",
        email: "javier.ortega@ejemplo.es",
        phone: "+34 677 888 999",
        attending: false,
        companionsCount: 0,
        hasAllergy: false,
        allergiesDetail: "",
        hasIntolerance: false,
        intolerancesDetail: "",
        dietType: "Ninguna",
        dietOtherDetail: "",
        specialDietaryNeeds: "",
        dedication: "Sentimos mucho no poder acompañaros ese día, os mandamos un abrazo enorme.",
        createdAt: now,
        updatedAt: now
      }
    ];

    try {
      if (isFirebaseReady && db && user) {
        const batch = writeBatch(db);
        const colRef = collection(db, "artifacts", appId, "public", "data", "guests");
        samples.forEach((s) => batch.set(doc(colRef, s.id), s));
        await batch.commit();
      }
      const merged = [...samples, ...guests.filter((g) => !g.id.startsWith("sample_"))];
      setGuests(merged);
      await syncWithGoogleSheets(merged, true);
      showToast("Invitados de ejemplo cargados.", "success");
    } catch (err) {
      console.error(err);
      showToast("Error cargando ejemplos.", "error");
    }
  };

  const handleClearSampleGuests = async () => {
    const sampleDocs = guests.filter((g) => g.id.startsWith("sample_"));
    try {
      if (isFirebaseReady && db && user) {
        const batch = writeBatch(db);
        const colRef = collection(db, "artifacts", appId, "public", "data", "guests");
        sampleDocs.forEach((s) => batch.delete(doc(colRef, s.id)));
        await batch.commit();
      }
      const remaining = guests.filter((g) => !g.id.startsWith("sample_"));
      setGuests(remaining);
      await syncWithGoogleSheets(remaining, true);
      showToast("Datos de ejemplo eliminados.", "info");
    } catch (err) {
      console.error(err);
      showToast("Error al limpiar ejemplos.", "error");
    }
  };

  // Estadísticas en tiempo real
  const stats = useMemo(() => {
    const totalRegistered = guests.length;
    const attendingList = guests.filter((g) => g.attending === true);
    const notAttendingList = guests.filter((g) => g.attending === false);
    const companionsList = guests.filter((g) => !g.isPrimary && g.attending === true);
    const dietaryAlertsList = attendingList.filter(
      (g) =>
        g.hasAllergy ||
        g.hasIntolerance ||
        (g.dietType && g.dietType !== "Ninguna") ||
        g.specialDietaryNeeds
    );

    return {
      totalRegistered,
      attendingCount: attendingList.length,
      notAttendingCount: notAttendingList.length,
      companionsCount: companionsList.length,
      dietaryAlertsCount: dietaryAlertsList.length,
      dietaryAlertsList
    };
  }, [guests]);

  // Exportación multi-hoja (5 hojas) compatible con Google Sheets / Excel
  const exportMultiSheetWorkbook = () => {
    const escapeXml = (val) =>
      String(val ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");

    const buildSheetXml = (sheetName, rows) => {
      const rowsXml = rows
        .map(
          (row, rIdx) =>
            `<Row>${row
              .map((cell) => {
                const isNum = typeof cell === "number" && !isNaN(cell);
                const style = rIdx === 0 ? ' ss:StyleID="Header"' : "";
                return `<Cell${style}><Data ss:Type="${isNum ? "Number" : "String"}">${escapeXml(
                  cell
                )}</Data></Cell>`;
              })
              .join("")}</Row>`
        )
        .join("");
      return `<Worksheet ss:Name="${escapeXml(sheetName)}"><Table>${rowsXml}</Table></Worksheet>`;
    };

    const sheet1 = [
      ["MÉTRICA DE LA BODA", "VALOR", "DETALLE"],
      ["Total de invitados registrados", stats.totalRegistered, "Titulares + Acompañantes"],
      ["Total de personas que asistirán", stats.attendingCount, "Adultos confirmados"],
      ["Total de personas que no asistirán", stats.notAttendingCount, "Declinaciones registradas"],
      ["Total de acompañantes asistentes", stats.companionsCount, "Acompañantes vinculados"],
      ["Personas con alergias o dieta especial", stats.dietaryAlertsCount, "Requieren menú adaptado"],
      ["Fecha de exportación", new Date().toLocaleString("es-ES"), config.coupleNames]
    ];

    const sheet2 = [
      [
        "Nombre",
        "Apellidos",
        "Teléfono",
        "Correo Electrónico",
        "Estado",
        "Grupo o Familia",
        "Rol",
        "Nº Acompañantes",
        "Código",
        "Fecha de Registro",
        "Última Modificación"
      ],
      ...guests.map((g) => [
        g.firstName,
        g.lastName,
        g.phone || "-",
        g.email || "-",
        g.attending ? "Asiste" : "No asiste",
        g.groupName || "-",
        g.isPrimary ? "Titular" : "Acompañante",
        g.isPrimary ? Number(g.companionsCount || 0) : 0,
        g.editCode,
        formatDateTimeES(g.createdAt),
        formatDateTimeES(g.updatedAt)
      ])
    ];

    const sheet3 = [
      [
        "Nombre Completo",
        "Estado",
        "Alergias",
        "Intolerancias",
        "Tipo de Alimentación",
        "Otras Necesidades",
        "Grupo / Familia"
      ],
      ...guests
        .filter((g) => g.attending)
        .map((g) => [
          `${g.firstName} ${g.lastName}`,
          "Asiste",
          g.hasAllergy ? g.allergiesDetail || "Sí" : "No",
          g.hasIntolerance ? g.intolerancesDetail || "Sí" : "No",
          g.dietType === "Otra" ? g.dietOtherDetail || "Otra" : g.dietType || "Ninguna",
          g.specialDietaryNeeds || "-",
          g.groupName || "-"
        ])
    ];

    const sheet4 = [
      ["Nombre Completo", "Rol", "Grupo", "Confirmación", "Código Edición", "Última Modificación"],
      ...guests.map((g) => [
        `${g.firstName} ${g.lastName}`,
        g.isPrimary ? "Titular" : "Acompañante",
        g.groupName || "-",
        g.attending ? "Sí, allí estaré" : "No podré asistir",
        g.editCode,
        formatDateTimeES(g.updatedAt)
      ])
    ];

    const sheet5 = [
      ["Nombre del Invitado", "Estado", "Dedicatoria", "Observaciones Alimentarias"],
      ...guests
        .filter((g) => g.isPrimary)
        .map((g) => [
          `${g.firstName} ${g.lastName}`,
          g.attending ? "Asiste" : "No asiste",
          g.dedication || "-",
          g.specialDietaryNeeds || "-"
        ])
    ];

    const workbookXml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="Header">
   <Font ss:Bold="1" ss:Color="#FFFFFF"/>
   <Interior ss:Color="#6B7B5E" ss:Pattern="Solid"/>
  </Style>
 </Styles>
 ${buildSheetXml("RESUMEN GENERAL", sheet1)}
 ${buildSheetXml("LISTA DE INVITADOS", sheet2)}
 ${buildSheetXml("ALERGIAS E INTOLERANCIAS", sheet3)}
 ${buildSheetXml("DETALLES DE ASISTENCIA", sheet4)}
 ${buildSheetXml("DEDICATORIAS Y OBSERVACIONES", sheet5)}
</Workbook>`;

    const blob = new Blob([workbookXml], { type: "application/vnd.ms-excel;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `Invitados_Boda_${config.coupleNames.replace(/[^a-zA-Z0-9]/g, "_")}.xls`;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    URL.revokeObjectURL(url);
    showToast("Archivo de 5 hojas descargado para Google Sheets / Excel.", "success");
  };

  // ==========================================================================
  // RENDERIZADO DEL PANEL PRIVADO DE LOS NOVIOS
  // ==========================================================================
  if (isAdminAuthenticated && showAdminPanel) {
    return (
      <AdminDashboard
        config={config}
        guests={guests}
        stats={stats}
        onSaveConfig={handleSaveConfig}
        onSyncSheets={() => syncWithGoogleSheets(guests, false)}
        onExportWorkbook={exportMultiSheetWorkbook}
        onDeleteGuest={handleDeleteGuest}
        onEditGroup={(code) => {
          setShowAdminPanel(false);
          handleLoadGroupByCode(code);
        }}
        onLoadSamples={handleLoadSampleGuests}
        onClearSamples={handleClearSampleGuests}
        onExitToInvite={() => setShowAdminPanel(false)}
        onLogout={handleAdminLogout}
        toast={toast}
      />
    );
  }

  // ==========================================================================
  // RENDERIZADO DE LA INVITACIÓN PÚBLICA DE BODA
  // ==========================================================================
  return (
    <div className="min-h-screen bg-[#FAF8F5] text-[#2C2C2A] selection:bg-[#6B7B5E]/20 selection:text-[#2C2C2A]">
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,500;0,600;0,700;1,400;1,600&family=Plus+Jakarta+Sans:wght@300;400;500;600;700&display=swap');
        .font-serif-editorial { font-family: 'Cormorant Garamond', Georgia, serif; }
        .font-sans-clean { font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif; }
        @keyframes fadeUpSmooth {
          from { opacity: 0; transform: translateY(14px); }
          to { opacity: 1; transform: translateY(0); }
        }
        .animate-fade-up { animation: fadeUpSmooth 0.65s ease-out both; }
      `}</style>

      {/* Notificación Toast */}
      {toast && (
        <div className="fixed bottom-5 right-5 z-[60] max-w-sm font-sans-clean">
          <div
            className={`flex items-center gap-3 px-4 py-3.5 rounded-2xl shadow-xl border text-xs sm:text-sm ${
              toast.type === "error"
                ? "bg-red-900 text-white border-red-700"
                : toast.type === "info"
                ? "bg-[#2C2C2A] text-[#FAF8F5] border-[#C5A46D]/40"
                : "bg-[#4F5D44] text-white border-[#C5A46D]/50"
            }`}
          >
            <CheckCircle2 className="w-4 h-4 shrink-0 text-[#C5A46D]" />
            <span className="leading-snug">{toast.message}</span>
          </div>
        </div>
      )}

      {/* Cabecera superior minimalista */}
      <header className="sticky top-0 z-30 bg-[#FAF8F5]/90 backdrop-blur-md border-b border-[#C5A46D]/20">
        <div className="max-w-5xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between">
          <a
            href="#portada"
            className="font-serif-editorial text-2xl font-semibold tracking-wide text-[#4F5D44]"
          >
            {config.coupleNames}
          </a>

          <div className="flex items-center gap-2 sm:gap-3">
            <button
              type="button"
              onClick={() => {
                setLookupCodeInput("");
                setLookupError("");
                setActiveModal("editLookup");
              }}
              className="hidden sm:inline-flex items-center gap-1.5 px-3.5 py-2 rounded-full text-xs font-sans-clean font-medium text-[#4F5D44] border border-[#6B7B5E]/30 hover:bg-[#6B7B5E]/10 transition-all"
            >
              <Edit3 className="w-3.5 h-3.5" />
              Modificar respuesta
            </button>
            <button
              type="button"
              onClick={openNewRsvp}
              className="inline-flex items-center gap-2 px-4 sm:px-5 py-2.5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-[#FFFDF9] font-sans-clean text-xs font-semibold uppercase tracking-wider shadow-sm transition-all"
            >
              <Heart className="w-3.5 h-3.5 fill-current" />
              Confirmar
            </button>
          </div>
        </div>
      </header>

      {/* 1. PORTADA PRINCIPAL */}
      <section
        id="portada"
        className="relative min-h-[84vh] flex items-center justify-center py-12 px-4 sm:px-8 overflow-hidden bg-gradient-to-b from-[#F2ECE4]/75 via-[#FAF8F5] to-[#FAF8F5]"
      >
        <BotanicalCorner className="w-40 h-40 sm:w-60 sm:h-60 absolute top-0 left-0 pointer-events-none" />
        <BotanicalCorner className="w-40 h-40 sm:w-60 sm:h-60 absolute bottom-0 right-0 rotate-180 pointer-events-none" />

        <div className="max-w-5xl mx-auto w-full grid grid-cols-1 lg:grid-cols-12 gap-10 lg:gap-12 items-center relative z-10">
          <div className="lg:col-span-7 text-center lg:text-left space-y-6 animate-fade-up">
            <div className="inline-flex items-center gap-2 px-4 py-1.5 rounded-full bg-[#FFFDF9] border border-[#C5A46D]/40 text-[#8C6D3F] font-sans-clean text-xs uppercase tracking-[0.22em]">
              <Sparkles className="w-3.5 h-3.5 text-[#C5A46D]" />
              ¡Nos Casamos!
            </div>

            <h1 className="font-serif-editorial text-5xl sm:text-6xl lg:text-7xl font-normal text-[#2C2C2A] leading-[1.08]">
              {config.coupleNames}
            </h1>

            <p className="font-serif-editorial italic text-2xl sm:text-3xl text-[#6B7B5E]">
              {config.dateDisplay}
            </p>

            <p className="font-sans-clean text-base sm:text-lg text-[#5C5B57] max-w-xl mx-auto lg:mx-0 leading-relaxed font-light">
              «{config.heroQuote}»
            </p>

            {/* Cuenta atrás en tiempo real */}
            <div className="pt-1">
              <p className="font-sans-clean text-[11px] uppercase tracking-[0.22em] text-[#8C6D3F] mb-3">
                {timeLeft.isPast ? "¡Hoy es el gran día!" : "Cuenta atrás para el gran día"}
              </p>
              <div className="grid grid-cols-4 gap-2.5 sm:gap-4 max-w-md mx-auto lg:mx-0">
                {[
                  { label: "Días", value: timeLeft.days },
                  { label: "Horas", value: timeLeft.hours },
                  { label: "Minutos", value: timeLeft.minutes },
                  { label: "Segundos", value: timeLeft.seconds }
                ].map((unit) => (
                  <div
                    key={unit.label}
                    className="bg-[#FFFDF9] border border-[#C5A46D]/30 rounded-2xl py-3.5 px-2 text-center shadow-sm"
                  >
                    <span className="block font-serif-editorial text-3xl sm:text-4xl font-semibold text-[#4F5D44]">
                      {String(unit.value).padStart(2, "0")}
                    </span>
                    <span className="block font-sans-clean text-[10px] uppercase tracking-[0.18em] text-[#7A7872] mt-1">
                      {unit.label}
                    </span>
                  </div>
                ))}
              </div>
            </div>

            {/* Botones principales */}
            <div className="pt-3 flex flex-col sm:flex-row items-center justify-center lg:justify-start gap-3.5">
              <a
                href="#ubicaciones"
                className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-8 py-4 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-[#FFFDF9] font-sans-clean text-xs sm:text-sm font-semibold tracking-wider uppercase shadow-md transition-all"
              >
                Abrir invitación
                <ArrowRight className="w-4 h-4" />
              </a>
              <button
                type="button"
                onClick={openNewRsvp}
                className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-7 py-4 rounded-full bg-[#FFFDF9] hover:bg-[#F2ECE4] text-[#4F5D44] border border-[#C5A46D]/60 font-sans-clean text-xs sm:text-sm font-semibold tracking-wider uppercase transition-all"
              >
                <Heart className="w-4 h-4 text-[#6B7B5E]" />
                Confirmar asistencia
              </button>
            </div>
          </div>

          {/* Fotografía de los novios */}
          <div className="lg:col-span-5 flex justify-center">
            <div className="relative w-full max-w-sm sm:max-w-md">
              <div className="absolute -inset-3 rounded-t-[180px] rounded-b-3xl border border-[#C5A46D]/50 translate-x-2 translate-y-2 pointer-events-none" />
              <div className="relative rounded-t-[180px] rounded-b-3xl overflow-hidden shadow-xl border-4 border-[#FFFDF9] aspect-[3/4] bg-[#F2ECE4]">
                <img
                  src={config.heroImage}
                  alt={config.coupleNames}
                  className="w-full h-full object-cover"
                />
                <div className="absolute inset-0 bg-gradient-to-t from-black/35 via-transparent to-transparent" />
                <div className="absolute bottom-5 inset-x-0 text-center text-[#FFFDF9] px-4">
                  <p className="font-serif-editorial italic text-xl">{config.dateDisplay}</p>
                </div>
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* 2. UBICACIONES: CEREMONIA / IGLESIA Y CELEBRACIÓN / FINCA */}
      <section
        id="ubicaciones"
        className="py-16 sm:py-20 px-4 sm:px-8 bg-[#FFFDF9] border-t border-[#C5A46D]/15"
      >
        <div className="max-w-5xl mx-auto">
          <div className="text-center max-w-2xl mx-auto mb-12">
            <span className="font-sans-clean text-xs uppercase tracking-[0.24em] text-[#8C6D3F]">
              Dónde nos vemos
            </span>
            <h2 className="font-serif-editorial text-4xl sm:text-5xl text-[#2C2C2A] mt-2">
              Ubicaciones de la Boda
            </h2>
            <BotanicalDivider />
            <p className="font-sans-clean text-sm sm:text-base text-[#5C5B57] font-light leading-relaxed">
              {config.introText}
            </p>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 gap-6 sm:gap-8">
            {/* Tarjeta 1: Ceremonia / Iglesia */}
            <div className="bg-[#FAF8F5] rounded-3xl p-7 sm:p-8 border border-[#C5A46D]/30 shadow-sm flex flex-col justify-between">
              <div>
                <div className="flex items-center justify-between gap-3 mb-5">
                  <div className="w-12 h-12 rounded-2xl bg-[#F2ECE4] flex items-center justify-center text-[#6B7B5E]">
                    <Church className="w-6 h-6" />
                  </div>
                  <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-[#FFFDF9] border border-[#C5A46D]/35 font-sans-clean text-xs font-semibold text-[#4F5D44]">
                    <Clock className="w-3.5 h-3.5 text-[#8C6D3F]" />
                    {config.churchTime} h
                  </span>
                </div>

                <span className="font-sans-clean text-[11px] uppercase tracking-[0.2em] text-[#8C6D3F] font-semibold">
                  {config.churchTitle}
                </span>
                <h3 className="font-serif-editorial text-3xl text-[#2C2C2A] mt-1 mb-2">
                  {config.churchName}
                </h3>
                <p className="font-sans-clean text-sm text-[#5C5B57] leading-relaxed mb-5 flex items-start gap-2">
                  <MapPin className="w-4 h-4 text-[#6B7B5E] shrink-0 mt-0.5" />
                  <span>{config.churchAddress}</span>
                </p>

                {config.churchMapsEmbedUrl && (
                  <div className="rounded-2xl overflow-hidden border border-[#C5A46D]/30 h-44 bg-[#F2ECE4]">
                    <iframe
                      title="Mapa de la Ceremonia"
                      src={config.churchMapsEmbedUrl}
                      className="w-full h-full border-0"
                      loading="lazy"
                    />
                  </div>
                )}
              </div>

              <a
                href={config.churchMapsUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="mt-6 w-full inline-flex items-center justify-center gap-2 py-3.5 px-5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-[#FFFDF9] font-sans-clean text-xs font-semibold uppercase tracking-wider transition-all"
              >
                <ExternalLink className="w-4 h-4" />
                Cómo llegar
              </a>
            </div>

            {/* Tarjeta 2: Celebración / Finca */}
            <div className="bg-[#FAF8F5] rounded-3xl p-7 sm:p-8 border border-[#C5A46D]/30 shadow-sm flex flex-col justify-between">
              <div>
                <div className="flex items-center justify-between gap-3 mb-5">
                  <div className="w-12 h-12 rounded-2xl bg-[#F2ECE4] flex items-center justify-center text-[#6B7B5E]">
                    <Wine className="w-6 h-6" />
                  </div>
                  <span className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-[#FFFDF9] border border-[#C5A46D]/35 font-sans-clean text-xs font-semibold text-[#4F5D44]">
                    <Clock className="w-3.5 h-3.5 text-[#8C6D3F]" />
                    {config.venueTime} h
                  </span>
                </div>

                <span className="font-sans-clean text-[11px] uppercase tracking-[0.2em] text-[#8C6D3F] font-semibold">
                  {config.venueTitle}
                </span>
                <h3 className="font-serif-editorial text-3xl text-[#2C2C2A] mt-1 mb-2">
                  {config.venueName}
                </h3>
                <p className="font-sans-clean text-sm text-[#5C5B57] leading-relaxed mb-5 flex items-start gap-2">
                  <MapPin className="w-4 h-4 text-[#6B7B5E] shrink-0 mt-0.5" />
                  <span>{config.venueAddress}</span>
                </p>

                {config.venueMapsEmbedUrl && (
                  <div className="rounded-2xl overflow-hidden border border-[#C5A46D]/30 h-44 bg-[#F2ECE4]">
                    <iframe
                      title="Mapa de la Finca"
                      src={config.venueMapsEmbedUrl}
                      className="w-full h-full border-0"
                      loading="lazy"
                    />
                  </div>
                )}
              </div>

              <a
                href={config.venueMapsUrl}
                target="_blank"
                rel="noopener noreferrer"
                className="mt-6 w-full inline-flex items-center justify-center gap-2 py-3.5 px-5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-[#FFFDF9] font-sans-clean text-xs font-semibold uppercase tracking-wider transition-all"
              >
                <ExternalLink className="w-4 h-4" />
                Cómo llegar
              </a>
            </div>
          </div>
        </div>
      </section>

      {/* 3. AVISO BODA SOLO ADULTOS Y TELÉFONOS DE CONTACTO */}
      <section className="py-14 px-4 sm:px-8 bg-[#F2ECE4]/55 border-y border-[#C5A46D]/20">
        <div className="max-w-5xl mx-auto grid grid-cols-1 md:grid-cols-2 gap-6 sm:gap-8">
          {/* Boda solo para adultos */}
          <div className="bg-[#FFFDF9] rounded-3xl p-7 sm:p-8 border border-[#C5A46D]/30 shadow-sm flex flex-col justify-center text-center">
            <div className="w-12 h-12 rounded-2xl bg-[#F2ECE4] text-[#8C6D3F] flex items-center justify-center mx-auto mb-4">
              <Sparkles className="w-6 h-6" />
            </div>
            <h3 className="font-serif-editorial text-3xl text-[#2C2C2A]">
              {config.adultsOnlyTitle}
            </h3>
            <p className="font-sans-clean text-sm text-[#5C5B57] mt-3 leading-relaxed">
              {config.adultsOnlyMessage}
            </p>
          </div>

          {/* Teléfonos de contacto */}
          <div className="bg-[#FFFDF9] rounded-3xl p-7 sm:p-8 border border-[#C5A46D]/30 shadow-sm flex flex-col justify-center text-center">
            <div className="w-12 h-12 rounded-2xl bg-[#F2ECE4] text-[#6B7B5E] flex items-center justify-center mx-auto mb-4">
              <Phone className="w-6 h-6" />
            </div>
            <h3 className="font-serif-editorial text-3xl text-[#2C2C2A]">
              Teléfonos de Contacto
            </h3>
            <p className="font-sans-clean text-sm text-[#5C5B57] mt-2 leading-relaxed">
              Si tienes cualquier consulta, llámanos o escríbenos por WhatsApp:
            </p>

            <div className="mt-5 space-y-2.5">
              {[
                { name: config.contactName1, phone: config.contactPhone1 },
                { name: config.contactName2, phone: config.contactPhone2 }
              ]
                .filter((c) => c.phone)
                .map((person, index) => {
                  const digitsOnly = person.phone.replace(/[^0-9]/g, "");
                  return (
                    <div
                      key={index}
                      className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 rounded-2xl bg-[#FAF8F5] border border-[#C5A46D]/30 text-xs font-sans-clean"
                    >
                      <span className="font-semibold text-[#2C2C2A]">
                        {person.name ? `${person.name}: ` : ""}
                        {person.phone}
                      </span>
                      <div className="flex items-center gap-2">
                        <a
                          href={`tel:${person.phone.replace(/\s+/g, "")}`}
                          className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#FFFDF9] hover:bg-[#F2ECE4] border border-[#C5A46D]/35 text-[#4F5D44] font-semibold"
                        >
                          <Phone className="w-3 h-3" />
                          Llamar
                        </a>
                        {digitsOnly && (
                          <a
                            href={`https://wa.me/${digitsOnly}`}
                            target="_blank"
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-[#6B7B5E] hover:bg-[#4F5D44] text-white font-semibold"
                          >
                            <MessageCircle className="w-3 h-3" />
                            WhatsApp
                          </a>
                        )}
                      </div>
                    </div>
                  );
                })}
            </div>
          </div>
        </div>
      </section>

      {/* 4. LLAMADA A LA ACCIÓN: CONFIRMAR O MODIFICAR ASISTENCIA */}
      <section className="py-16 sm:py-20 px-4 sm:px-8 bg-[#FFFDF9]">
        <div className="max-w-4xl mx-auto bg-gradient-to-br from-[#F2ECE4] via-[#FAF8F5] to-[#F2ECE4] rounded-[2.2rem] p-8 sm:p-14 border border-[#C5A46D]/40 text-center shadow-sm relative overflow-hidden">
          <BotanicalCorner className="w-36 h-36 absolute -top-3 -left-3 opacity-70 pointer-events-none" />
          <BotanicalCorner className="w-36 h-36 absolute -bottom-3 -right-3 rotate-180 opacity-70 pointer-events-none" />

          <span className="font-sans-clean text-xs uppercase tracking-[0.24em] text-[#8C6D3F]">
            Confirma antes del {config.rsvpDeadline}
          </span>
          <h2 className="font-serif-editorial text-4xl sm:text-5xl text-[#2C2C2A] mt-3">
            ¿Nos acompañas en nuestro gran día?
          </h2>
          <p className="font-sans-clean text-sm sm:text-base text-[#5C5B57] max-w-xl mx-auto mt-4 leading-relaxed">
            Completa tu confirmación para indicar si asistirás, tus acompañantes y las alergias o intolerancias alimentarias de cada persona.
          </p>

          <div className="mt-8 flex flex-col sm:flex-row items-center justify-center gap-4">
            <button
              type="button"
              onClick={openNewRsvp}
              className="w-full sm:w-auto inline-flex items-center justify-center gap-3 px-10 py-4 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-[#FFFDF9] font-sans-clean text-sm font-semibold uppercase tracking-[0.16em] shadow-lg transition-all"
            >
              <Heart className="w-4 h-4 fill-current" />
              CONFIRMAR ASISTENCIA
            </button>

            <button
              type="button"
              onClick={() => {
                setLookupCodeInput("");
                setLookupError("");
                setActiveModal("editLookup");
              }}
              className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-7 py-4 rounded-full bg-[#FFFDF9] hover:bg-[#F2ECE4] text-[#4F5D44] border border-[#6B7B5E]/35 font-sans-clean text-xs font-semibold uppercase tracking-wider transition-all"
            >
              <Edit3 className="w-4 h-4" />
              Modificar confirmación existente
            </button>
          </div>
        </div>
      </section>

      {/* PIE DE PÁGINA CON PRIVACIDAD RGPD Y ACCESO DISCRETO NOVIOS */}
      <footer className="bg-[#2C2C2A] text-[#FAF8F5] pt-12 pb-10 px-4 sm:px-8">
        <div className="max-w-5xl mx-auto text-center">
          <h2 className="font-serif-editorial text-4xl text-[#FFFDF9]">{config.coupleNames}</h2>
          <p className="font-serif-editorial italic text-xl text-[#C5A46D] mt-1">
            ¡Os esperamos con mucha ilusión!
          </p>

          <div className="h-px w-full bg-white/10 my-7" />

          <div className="flex flex-col sm:flex-row items-center justify-between gap-4 font-sans-clean text-xs text-neutral-400">
            <p>
              © {new Date().getFullYear()} {config.coupleNames}
            </p>

            <div className="flex flex-wrap items-center justify-center gap-5">
              <button
                type="button"
                onClick={() => setActiveModal("privacy")}
                className="hover:text-[#C5A46D] underline underline-offset-4 transition-colors"
              >
                Política de Privacidad (RGPD)
              </button>

              <button
                type="button"
                onClick={() => {
                  if (isAdminAuthenticated) {
                    setShowAdminPanel(true);
                  } else {
                    setLoginForm({ username: "", password: "" });
                    setLoginError("");
                    setActiveModal("adminLogin");
                  }
                }}
                className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-full bg-white/5 hover:bg-white/15 text-[#C5A46D] border border-[#C5A46D]/30 transition-all"
              >
                <Lock className="w-3.5 h-3.5" />
                Acceso Novios
              </button>
            </div>
          </div>
        </div>
      </footer>

      {/* MODAL 1: FORMULARIO RSVP */}
      {activeModal === "rsvp" && (
        <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-3 sm:p-6 overflow-y-auto">
          <div className="bg-[#FFFDF9] w-full max-w-3xl rounded-3xl shadow-2xl border border-[#C5A46D]/35 overflow-hidden my-auto max-h-[92vh] flex flex-col">
            <div className="px-6 sm:px-8 py-5 bg-[#F2ECE4] border-b border-[#C5A46D]/25 flex items-center justify-between shrink-0">
              <div>
                <span className="font-sans-clean text-[11px] uppercase tracking-[0.2em] text-[#8C6D3F]">
                  {rsvpForm.groupId
                    ? `Modificando confirmación (${rsvpForm.editCode})`
                    : "Confirmación de Asistencia"}
                </span>
                <h3 className="font-serif-editorial text-2xl sm:text-3xl text-[#2C2C2A]">
                  {config.coupleNames}
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setActiveModal(null)}
                className="p-2 rounded-full hover:bg-black/5 text-[#5C5B57]"
                aria-label="Cerrar"
              >
                <X className="w-6 h-6" />
              </button>
            </div>

            <div className="p-6 sm:p-8 overflow-y-auto space-y-7 font-sans-clean">
              {rsvpCompletedResult ? (
                <div className="text-center py-6 space-y-6">
                  <div className="w-16 h-16 rounded-full bg-[#6B7B5E]/15 text-[#6B7B5E] flex items-center justify-center mx-auto">
                    {rsvpCompletedResult.attending ? (
                      <Heart className="w-8 h-8 fill-current" />
                    ) : (
                      <CheckCircle2 className="w-8 h-8" />
                    )}
                  </div>

                  {rsvpCompletedResult.attending ? (
                    <>
                      <h4 className="font-serif-editorial text-3xl sm:text-4xl text-[#2C2C2A]">
                        ¡Qué alegría contar contigo, {rsvpCompletedResult.fullName}!
                      </h4>
                      <p className="text-sm sm:text-base text-[#5C5B57] max-w-lg mx-auto leading-relaxed">
                        Hemos guardado tu respuesta para{" "}
                        <strong>
                          {rsvpCompletedResult.totalPeople}{" "}
                          {rsvpCompletedResult.totalPeople === 1 ? "persona" : "personas"}
                        </strong>{" "}
                        y todas las preferencias alimentarias registradas.
                      </p>
                    </>
                  ) : (
                    <>
                      <h4 className="font-serif-editorial text-3xl sm:text-4xl text-[#2C2C2A]">
                        Sentiremos mucho tu ausencia, {rsvpCompletedResult.fullName}
                      </h4>
                      <p className="text-sm sm:text-base text-[#5C5B57] max-w-lg mx-auto leading-relaxed">
                        Hemos registrado que no podrás asistir. Muchas gracias por avisarnos con cariño.
                      </p>
                    </>
                  )}

                  <div className="bg-[#F2ECE4] border border-[#C5A46D]/40 rounded-2xl p-6 max-w-md mx-auto">
                    <p className="text-xs uppercase tracking-widest text-[#8C6D3F] font-semibold">
                      Tu Código Individual de Modificación
                    </p>
                    <div className="mt-2 flex items-center justify-center gap-3">
                      <span className="font-mono text-2xl font-bold tracking-wider text-[#2C2C2A] bg-[#FFFDF9] px-4 py-2 rounded-xl border border-[#C5A46D]/30">
                        {rsvpCompletedResult.editCode}
                      </span>
                      <button
                        type="button"
                        onClick={() => {
                          navigator.clipboard?.writeText(rsvpCompletedResult.editCode);
                          showToast("Código copiado.", "success");
                        }}
                        className="p-2.5 rounded-xl bg-[#6B7B5E] text-white hover:bg-[#4F5D44]"
                        title="Copiar código"
                      >
                        <Copy className="w-4 h-4" />
                      </button>
                    </div>
                    <p className="text-xs text-[#5C5B57] mt-3 leading-relaxed">
                      Guarda este código si deseas modificar tu confirmación o actualizar alergias o acompañantes más adelante sin crear duplicados.
                    </p>
                  </div>

                  <button
                    type="button"
                    onClick={() => setActiveModal(null)}
                    className="px-8 py-3.5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold uppercase tracking-wider"
                  >
                    Volver a la invitación
                  </button>
                </div>
              ) : (
                <form onSubmit={handleRsvpSubmit} className="space-y-7">
                  {/* 1. Datos personales */}
                  <div className="space-y-4">
                    <h4 className="font-serif-editorial text-2xl text-[#2C2C2A] border-b border-[#F2ECE4] pb-2">
                      1. Datos Personales
                    </h4>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                      <div>
                        <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                          Nombre *
                        </label>
                        <input
                          type="text"
                          required
                          value={rsvpForm.firstName}
                          onChange={(e) => setRsvpForm({ ...rsvpForm, firstName: e.target.value })}
                          placeholder="Tu nombre"
                          className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                          Apellidos *
                        </label>
                        <input
                          type="text"
                          required
                          value={rsvpForm.lastName}
                          onChange={(e) => setRsvpForm({ ...rsvpForm, lastName: e.target.value })}
                          placeholder="Tus apellidos"
                          className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                          Correo electrónico (opcional)
                        </label>
                        <input
                          type="email"
                          value={rsvpForm.email}
                          onChange={(e) => setRsvpForm({ ...rsvpForm, email: e.target.value })}
                          placeholder="correo@ejemplo.com"
                          className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                          Teléfono (opcional)
                        </label>
                        <input
                          type="tel"
                          value={rsvpForm.phone}
                          onChange={(e) => setRsvpForm({ ...rsvpForm, phone: e.target.value })}
                          placeholder="+34 600 000 000"
                          className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                        />
                      </div>
                    </div>
                  </div>

                  {/* 2. Confirmación */}
                  <div className="space-y-3">
                    <h4 className="font-serif-editorial text-2xl text-[#2C2C2A] border-b border-[#F2ECE4] pb-2">
                      2. ¿Vas a asistir a nuestra boda? *
                    </h4>
                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                      <button
                        type="button"
                        onClick={() => setRsvpForm({ ...rsvpForm, attending: true })}
                        className={`p-4 rounded-2xl border text-left flex items-center gap-3 transition-all ${
                          rsvpForm.attending
                            ? "bg-[#6B7B5E] text-white border-[#6B7B5E] shadow-sm"
                            : "bg-[#FAF8F5] text-[#2C2C2A] border-[#C5A46D]/30 hover:bg-[#F2ECE4]"
                        }`}
                      >
                        <Check className="w-5 h-5 shrink-0" />
                        <span className="font-medium text-sm">Sí, allí estaré</span>
                      </button>

                      <button
                        type="button"
                        onClick={() => setRsvpForm({ ...rsvpForm, attending: false })}
                        className={`p-4 rounded-2xl border text-left flex items-center gap-3 transition-all ${
                          !rsvpForm.attending
                            ? "bg-[#4A4945] text-white border-[#4A4945] shadow-sm"
                            : "bg-[#FAF8F5] text-[#2C2C2A] border-[#C5A46D]/30 hover:bg-[#F2ECE4]"
                        }`}
                      >
                        <X className="w-5 h-5 shrink-0" />
                        <span className="font-medium text-sm">Lo siento, no podré asistir</span>
                      </button>
                    </div>
                  </div>

                  {/* Solo si asiste: acompañantes y alimentación individual */}
                  {rsvpForm.attending && (
                    <>
                      <div className="space-y-4 bg-[#FAF8F5] p-5 rounded-2xl border border-[#C5A46D]/25">
                        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                          <div>
                            <h4 className="font-serif-editorial text-2xl text-[#2C2C2A]">
                              3. Acompañantes
                            </h4>
                            <p className="text-xs text-[#5C5B57]">
                              Cada acompañante tendrá su propio registro y cuestionario alimentario.
                            </p>
                          </div>
                          <div className="flex items-center gap-2">
                            <button
                              type="button"
                              onClick={() => handleCompanionCountChange(0)}
                              className={`px-4 py-2 rounded-xl text-xs font-semibold border ${
                                !rsvpForm.hasCompanions
                                  ? "bg-[#6B7B5E] text-white border-[#6B7B5E]"
                                  : "bg-[#FFFDF9] text-[#5C5B57] border-[#C5A46D]/30"
                              }`}
                            >
                              No
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                handleCompanionCountChange(
                                  rsvpForm.companions.length > 0 ? rsvpForm.companions.length : 1
                                )
                              }
                              className={`px-4 py-2 rounded-xl text-xs font-semibold border ${
                                rsvpForm.hasCompanions
                                  ? "bg-[#6B7B5E] text-white border-[#6B7B5E]"
                                  : "bg-[#FFFDF9] text-[#5C5B57] border-[#C5A46D]/30"
                              }`}
                            >
                              Sí
                            </button>
                          </div>
                        </div>

                        {rsvpForm.hasCompanions && (
                          <div className="space-y-4 pt-3 border-t border-[#C5A46D]/20">
                            <div className="flex items-center gap-3">
                              <label className="text-xs font-semibold text-[#2C2C2A]">
                                Número de acompañantes:
                              </label>
                              <select
                                value={rsvpForm.companions.length}
                                onChange={(e) => handleCompanionCountChange(e.target.value)}
                                className="px-3 py-2 rounded-xl bg-[#FFFDF9] border border-[#C5A46D]/40 text-sm font-medium"
                              >
                                {[1, 2, 3, 4, 5, 6, 7, 8].map((n) => (
                                  <option key={n} value={n}>
                                    {n} {n === 1 ? "acompañante" : "acompañantes"}
                                  </option>
                                ))}
                              </select>
                            </div>

                            {rsvpForm.companions.map((comp, idx) => (
                              <div
                                key={comp.id}
                                className="p-4 rounded-2xl bg-[#FFFDF9] border border-[#C5A46D]/30 space-y-4"
                              >
                                <span className="text-xs font-bold uppercase tracking-wider text-[#6B7B5E]">
                                  Acompañante {idx + 1}
                                </span>
                                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                                  <div>
                                    <label className="block text-xs font-medium text-[#5C5B57] mb-1">
                                      Nombre *
                                    </label>
                                    <input
                                      type="text"
                                      required
                                      value={comp.firstName}
                                      onChange={(e) => {
                                        const updated = [...rsvpForm.companions];
                                        updated[idx] = { ...comp, firstName: e.target.value };
                                        setRsvpForm({ ...rsvpForm, companions: updated });
                                      }}
                                      placeholder="Nombre del acompañante"
                                      className="w-full px-3.5 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                                    />
                                  </div>
                                  <div>
                                    <label className="block text-xs font-medium text-[#5C5B57] mb-1">
                                      Apellidos *
                                    </label>
                                    <input
                                      type="text"
                                      required
                                      value={comp.lastName}
                                      onChange={(e) => {
                                        const updated = [...rsvpForm.companions];
                                        updated[idx] = { ...comp, lastName: e.target.value };
                                        setRsvpForm({ ...rsvpForm, companions: updated });
                                      }}
                                      placeholder="Apellidos del acompañante"
                                      className="w-full px-3.5 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                                    />
                                  </div>
                                </div>

                                <DietarySubForm
                                  personLabel={comp.firstName || `Acompañante ${idx + 1}`}
                                  dietary={comp}
                                  onChange={(newDiet) => {
                                    const updated = [...rsvpForm.companions];
                                    updated[idx] = { ...comp, ...newDiet };
                                    setRsvpForm({ ...rsvpForm, companions: updated });
                                  }}
                                />
                              </div>
                            ))}
                          </div>
                        )}
                      </div>

                      <div className="space-y-3">
                        <h4 className="font-serif-editorial text-2xl text-[#2C2C2A] border-b border-[#F2ECE4] pb-2">
                          4. Alergias, Intolerancias y Alimentación
                        </h4>
                        <DietarySubForm
                          personLabel={rsvpForm.firstName || "Titular"}
                          dietary={rsvpForm.primaryDietary}
                          onChange={(newDiet) =>
                            setRsvpForm({ ...rsvpForm, primaryDietary: newDiet })
                          }
                        />
                      </div>
                    </>
                  )}

                  {/* Dedicatoria opcional */}
                  <div>
                    <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                      Dedicatoria o mensaje especial (opcional)
                    </label>
                    <textarea
                      rows="3"
                      value={rsvpForm.dedication}
                      onChange={(e) => setRsvpForm({ ...rsvpForm, dedication: e.target.value })}
                      placeholder="Déjanos unas palabras..."
                      className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                    />
                  </div>

                  {/* RGPD */}
                  <div className="bg-[#F2ECE4]/70 p-4 rounded-2xl border border-[#C5A46D]/25">
                    <label className="flex items-start gap-3 cursor-pointer">
                      <input
                        type="checkbox"
                        required
                        checked={rsvpForm.gdprAccepted}
                        onChange={(e) => setRsvpForm({ ...rsvpForm, gdprAccepted: e.target.checked })}
                        className="mt-1 rounded text-[#6B7B5E]"
                      />
                      <span className="text-xs text-[#5C5B57] leading-relaxed">
                        Acepto la{" "}
                        <button
                          type="button"
                          onClick={() => setActiveModal("privacy")}
                          className="underline text-[#4F5D44] font-semibold"
                        >
                          Política de Privacidad (RGPD)
                        </button>{" "}
                        y el tratamiento de mis datos y preferencias alimentarias para la organización de la boda.
                      </span>
                    </label>
                  </div>

                  <div className="flex flex-col sm:flex-row items-center justify-end gap-3 pt-1">
                    <button
                      type="button"
                      onClick={() => setActiveModal(null)}
                      className="w-full sm:w-auto px-6 py-3.5 rounded-full border border-[#C5A46D]/40 text-xs font-semibold uppercase tracking-wider text-[#5C5B57] hover:bg-[#F2ECE4]"
                    >
                      Cancelar
                    </button>
                    <button
                      type="submit"
                      disabled={rsvpSubmitting}
                      className="w-full sm:w-auto inline-flex items-center justify-center gap-2 px-8 py-4 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold uppercase tracking-widest shadow-md disabled:opacity-60"
                    >
                      <Send className="w-4 h-4" />
                      {rsvpSubmitting
                        ? "Guardando..."
                        : rsvpForm.groupId
                        ? "Actualizar confirmación"
                        : "Enviar confirmación"}
                    </button>
                  </div>
                </form>
              )}
            </div>
          </div>
        </div>
      )}

      {/* MODAL 2: MODIFICAR CONFIRMACIÓN POR CÓDIGO */}
      {activeModal === "editLookup" && (
        <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-[#FFFDF9] w-full max-w-md rounded-3xl p-7 border border-[#C5A46D]/35 shadow-2xl space-y-5 font-sans-clean">
            <div className="flex items-center justify-between">
              <h3 className="font-serif-editorial text-2xl text-[#2C2C2A]">
                Modificar Confirmación
              </h3>
              <button
                type="button"
                onClick={() => setActiveModal(null)}
                className="p-1.5 text-neutral-400 hover:text-neutral-700"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <p className="text-xs text-[#5C5B57] leading-relaxed">
              Introduce el código individual que recibiste al confirmar tu asistencia para editar tus datos, acompañantes o alergias sin duplicar registros.
            </p>
            <div className="space-y-3">
              <input
                type="text"
                value={lookupCodeInput}
                onChange={(e) => setLookupCodeInput(e.target.value.toUpperCase())}
                placeholder="Ej. LAUR-1024"
                className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/40 font-mono text-sm uppercase tracking-wider"
              />
              {lookupError && <p className="text-xs text-red-600">{lookupError}</p>}
              <button
                type="button"
                onClick={() => handleLoadGroupByCode()}
                className="w-full py-3.5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold uppercase tracking-wider"
              >
                Buscar y editar mi respuesta
              </button>
            </div>
          </div>
        </div>
      )}

      {/* MODAL 3: LOGIN PRIVADO DE NOVIOS (SIN MOSTRAR CLAVES) */}
      {activeModal === "adminLogin" && (
        <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4">
          <div className="bg-[#FFFDF9] w-full max-w-md rounded-3xl p-7 border border-[#C5A46D]/35 shadow-2xl space-y-5 font-sans-clean">
            <div className="flex items-center justify-between">
              <div className="flex items-center gap-2.5">
                <div className="w-10 h-10 rounded-xl bg-[#F2ECE4] flex items-center justify-center text-[#6B7B5E]">
                  <Lock className="w-5 h-5" />
                </div>
                <div>
                  <h3 className="font-serif-editorial text-2xl text-[#2C2C2A]">Acceso Novios</h3>
                  <p className="text-xs text-[#8C6D3F]">Panel privado de gestión</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setActiveModal(null)}
                className="p-1.5 text-neutral-400 hover:text-neutral-700"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleAdminLogin} className="space-y-4">
              <div>
                <label className="block text-xs font-semibold text-[#5C5B57] mb-1">Usuario</label>
                <input
                  type="text"
                  required
                  autoComplete="username"
                  value={loginForm.username}
                  onChange={(e) => setLoginForm({ ...loginForm, username: e.target.value })}
                  className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                />
              </div>
              <div>
                <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                  Contraseña
                </label>
                <input
                  type="password"
                  required
                  autoComplete="current-password"
                  value={loginForm.password}
                  onChange={(e) => setLoginForm({ ...loginForm, password: e.target.value })}
                  className="w-full px-4 py-3 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-sm"
                />
              </div>

              {loginError && <p className="text-xs text-red-600">{loginError}</p>}

              <button
                type="submit"
                className="w-full py-3.5 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold uppercase tracking-widest shadow-sm"
              >
                Entrar al panel
              </button>
            </form>
          </div>
        </div>
      )}

      {/* MODAL 4: POLÍTICA DE PRIVACIDAD RGPD */}
      {activeModal === "privacy" && (
        <div className="fixed inset-0 z-50 bg-black/60 backdrop-blur-sm flex items-center justify-center p-4 overflow-y-auto">
          <div className="bg-[#FFFDF9] w-full max-w-2xl rounded-3xl p-7 sm:p-8 border border-[#C5A46D]/35 shadow-2xl space-y-4 font-sans-clean my-auto max-h-[88vh] overflow-y-auto">
            <div className="flex items-center justify-between border-b border-[#F2ECE4] pb-3">
              <div className="flex items-center gap-2 text-[#4F5D44]">
                <ShieldCheck className="w-5 h-5" />
                <h3 className="font-serif-editorial text-2xl sm:text-3xl text-[#2C2C2A]">
                  Política de Privacidad y RGPD
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setActiveModal(null)}
                className="p-1.5 text-neutral-400 hover:text-neutral-700"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="text-xs sm:text-sm text-[#5C5B57] space-y-3 leading-relaxed">
              <p>
                <strong>Responsable del tratamiento:</strong> {config.coupleNames} (
                {config.contactEmail}), para la organización exclusiva de su enlace matrimonial.
              </p>
              <p>
                <strong>Finalidad y legitimación:</strong> Gestionar la confirmación de asistencia, los acompañantes y las alergias o intolerancias alimentarias con base en el consentimiento expreso del invitado (Art. 6.1.a y Art. 9.2.a RGPD).
              </p>
              <p>
                <strong>Conservación:</strong> Los datos se conservarán únicamente durante la organización de la boda y se eliminarán tras finalizar el evento.
              </p>
              <p>
                <strong>Derechos:</strong> Puedes modificar o solicitar la eliminación de tus datos mediante tu código individual o escribiendo a {config.contactEmail}.
              </p>
            </div>

            <div className="pt-2 text-right">
              <button
                type="button"
                onClick={() => setActiveModal(null)}
                className="px-6 py-2.5 rounded-full bg-[#6B7B5E] text-white text-xs font-semibold uppercase tracking-wider"
              >
                Entendido
              </button>
            </div>
          </div>
        </div>
      )}

      {isLoadingData && (
        <div className="sr-only" aria-live="polite">
          Cargando datos de la invitación...
        </div>
      )}
    </div>
  );
}

// ============================================================================
// 6. PANEL PRIVADO DE ADMINISTRACIÓN + GOOGLE SHEETS (5 HOJAS)
// ============================================================================
function AdminDashboard({
  config,
  guests,
  stats,
  onSaveConfig,
  onSyncSheets,
  onExportWorkbook,
  onDeleteGuest,
  onEditGroup,
  onLoadSamples,
  onClearSamples,
  onExitToInvite,
  onLogout,
  toast
}) {
  const [adminTab, setAdminTab] = useState("overview"); // 'overview' | 'guests' | 'sheets' | 'settings'
  const [searchTerm, setSearchTerm] = useState("");
  const [statusFilter, setStatusFilter] = useState("all");
  const [editableConfig, setEditableConfig] = useState(config);
  const [activeSheetPreview, setActiveSheetPreview] = useState(1);
  const [showScriptHelp, setShowScriptHelp] = useState(false);

  useEffect(() => {
    setEditableConfig(config);
  }, [config]);

  const filteredGuests = useMemo(() => {
    return guests.filter((g) => {
      const fullText =
        `${g.firstName || ""} ${g.lastName || ""} ${g.groupName || ""} ${g.editCode || ""} ${g.allergiesDetail || ""} ${g.intolerancesDetail || ""}`.toLowerCase();
      const matchesSearch = !searchTerm.trim() || fullText.includes(searchTerm.toLowerCase());

      if (!matchesSearch) return false;
      if (statusFilter === "attending") return g.attending === true;
      if (statusFilter === "not_attending") return g.attending === false;
      if (statusFilter === "allergies") {
        return (
          g.attending &&
          (g.hasAllergy ||
            g.hasIntolerance ||
            (g.dietType && g.dietType !== "Ninguna") ||
            g.specialDietaryNeeds)
        );
      }
      return true;
    });
  }, [guests, searchTerm, statusFilter]);

  const hasSampleData = guests.some((g) => g.id.startsWith("sample_"));

  return (
    <div className="min-h-screen bg-[#FAF8F5] text-[#2C2C2A] font-sans-clean">
      {toast && (
        <div className="fixed bottom-5 right-5 z-[60] max-w-sm">
          <div className="flex items-center gap-3 px-4 py-3.5 rounded-2xl shadow-xl bg-[#4F5D44] text-white border border-[#C5A46D]/50 text-xs sm:text-sm">
            <CheckCircle2 className="w-4 h-4 shrink-0 text-[#C5A46D]" />
            <span>{toast.message}</span>
          </div>
        </div>
      )}

      {/* Cabecera del panel privado */}
      <header className="bg-[#2C2C2A] text-[#FAF8F5] sticky top-0 z-30 border-b border-white/10">
        <div className="max-w-7xl mx-auto px-4 sm:px-8 py-4 flex flex-wrap items-center justify-between gap-4">
          <div>
            <span className="text-[11px] uppercase tracking-[0.2em] text-[#C5A46D] font-semibold">
              Panel Privado de los Novios
            </span>
            <h1 className="font-serif-editorial text-2xl sm:text-3xl text-white">
              Gestión de Invitados · {config.coupleNames}
            </h1>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <button
              type="button"
              onClick={onSyncSheets}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#6B7B5E] hover:bg-[#58674c] text-white text-xs font-semibold"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              Sincronizar Google Sheets
            </button>
            <button
              type="button"
              onClick={onExportWorkbook}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#C5A46D] hover:bg-[#b29159] text-[#2C2C2A] text-xs font-bold"
            >
              <Download className="w-3.5 h-3.5" />
              Descargar 5 Hojas
            </button>
            <button
              type="button"
              onClick={onExitToInvite}
              className="px-3.5 py-2 rounded-xl bg-white/10 hover:bg-white/20 text-xs font-medium"
            >
              Ver Invitación
            </button>
            <button
              type="button"
              onClick={onLogout}
              className="inline-flex items-center gap-1 px-3.5 py-2 rounded-xl bg-red-500/20 hover:bg-red-500/30 text-red-200 text-xs font-medium"
            >
              <LogOut className="w-3.5 h-3.5" />
              Salir
            </button>
          </div>
        </div>
      </header>

      {/* Pestañas */}
      <div className="bg-[#FFFDF9] border-b border-[#C5A46D]/25 px-4 sm:px-8">
        <div className="max-w-7xl mx-auto flex overflow-x-auto gap-2 py-2">
          {[
            { id: "overview", label: "Resumen y Alertas", icon: BarChart3 },
            { id: "guests", label: `Invitados (${guests.length})`, icon: Users },
            { id: "sheets", label: "Google Sheets (5 Hojas)", icon: FileSpreadsheet },
            { id: "settings", label: "Configuración Boda", icon: Settings }
          ].map((tab) => {
            const Icon = tab.icon;
            const active = adminTab === tab.id;
            return (
              <button
                type="button"
                key={tab.id}
                onClick={() => setAdminTab(tab.id)}
                className={`inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-semibold whitespace-nowrap transition-all ${
                  active
                    ? "bg-[#6B7B5E] text-white shadow-sm"
                    : "text-[#5C5B57] hover:bg-[#F2ECE4]"
                }`}
              >
                <Icon className="w-4 h-4" />
                {tab.label}
              </button>
            );
          })}
        </div>
      </div>

      <main className="max-w-7xl mx-auto px-4 sm:px-8 py-8 space-y-8">
        {/* Barra de datos de prueba */}
        <div className="bg-[#F2ECE4] border border-[#C5A46D]/35 rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="flex items-center gap-2.5 text-xs text-[#5C5B57]">
            <Database className="w-4 h-4 text-[#6B7B5E] shrink-0" />
            <span>
              Cada invitado y acompañante se guarda individualmente y se actualiza sin duplicados al editar su código.
            </span>
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onLoadSamples}
              className="px-3.5 py-1.5 rounded-xl bg-[#FFFDF9] hover:bg-white border border-[#C5A46D]/40 text-xs font-semibold text-[#4F5D44]"
            >
              + Cargar ejemplos
            </button>
            {hasSampleData && (
              <button
                type="button"
                onClick={onClearSamples}
                className="px-3.5 py-1.5 rounded-xl bg-red-50 hover:bg-red-100 border border-red-200 text-xs font-semibold text-red-700"
              >
                Borrar ejemplos
              </button>
            )}
          </div>
        </div>

        {/* PESTAÑA 1: RESUMEN Y ALERTAS */}
        {adminTab === "overview" && (
          <div className="space-y-8">
            <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
              {[
                {
                  label: "Total Registrados",
                  val: stats.totalRegistered,
                  sub: "Titulares + Acompañantes",
                  color: "text-[#2C2C2A]"
                },
                {
                  label: "Asistentes Confirmados",
                  val: stats.attendingCount,
                  sub: `Incluye ${stats.companionsCount} acompañantes`,
                  color: "text-[#6B7B5E]"
                },
                {
                  label: "No Asistirán",
                  val: stats.notAttendingCount,
                  sub: "Respuestas negativas",
                  color: "text-neutral-500"
                },
                {
                  label: "Alergias / Dietas",
                  val: stats.dietaryAlertsCount,
                  sub: "Atención en catering",
                  color: "text-amber-700"
                }
              ].map((m) => (
                <div
                  key={m.label}
                  className="bg-[#FFFDF9] p-5 rounded-2xl border border-[#C5A46D]/25 shadow-sm"
                >
                  <span className="text-xs text-[#7A7872] block">{m.label}</span>
                  <span className={`font-serif-editorial text-4xl font-bold mt-1 block ${m.color}`}>
                    {m.val}
                  </span>
                  <span className="text-[11px] text-[#8C6D3F] mt-1 block">{m.sub}</span>
                </div>
              ))}
            </div>

            {/* Alertas destacadas de alergias e intolerancias */}
            <div className="bg-[#FFFDF9] p-6 rounded-3xl border border-amber-300/60 shadow-sm space-y-4">
              <div className="flex items-center gap-2 text-amber-800">
                <AlertTriangle className="w-5 h-5 shrink-0" />
                <h3 className="font-serif-editorial text-2xl">
                  Alertas de Alergias, Intolerancias y Dietas Especiales
                </h3>
              </div>

              {stats.dietaryAlertsList.length === 0 ? (
                <p className="text-xs text-[#7A7872]">
                  No hay alertas alimentarias registradas por el momento.
                </p>
              ) : (
                <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                  {stats.dietaryAlertsList.map((person) => (
                    <div
                      key={person.id}
                      className="p-4 rounded-2xl bg-amber-50/60 border border-amber-200 text-xs space-y-1"
                    >
                      <div className="font-bold text-[#2C2C2A] text-sm">
                        {person.firstName} {person.lastName}{" "}
                        <span className="text-[11px] font-normal text-[#7A7872]">
                          ({person.groupName})
                        </span>
                      </div>
                      {person.hasAllergy && (
                        <p className="text-red-800 font-semibold">
                          Alergia: {person.allergiesDetail}
                        </p>
                      )}
                      {person.hasIntolerance && (
                        <p className="text-amber-900 font-semibold">
                          Intolerancia: {person.intolerancesDetail}
                        </p>
                      )}
                      {person.dietType && person.dietType !== "Ninguna" && (
                        <p className="text-[#4F5D44] font-medium">
                          Alimentación:{" "}
                          {person.dietType === "Otra" ? person.dietOtherDetail : person.dietType}
                        </p>
                      )}
                      {person.specialDietaryNeeds && (
                        <p className="text-[#5C5B57]">Nota: {person.specialDietaryNeeds}</p>
                      )}
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        )}

        {/* PESTAÑA 2: LISTA DE INVITADOS */}
        {adminTab === "guests" && (
          <div className="bg-[#FFFDF9] rounded-3xl border border-[#C5A46D]/25 shadow-sm overflow-hidden">
            <div className="p-6 border-b border-[#F2ECE4] flex flex-col md:flex-row md:items-center justify-between gap-4">
              <div className="relative flex-1 max-w-md">
                <Search className="w-4 h-4 text-neutral-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={searchTerm}
                  onChange={(e) => setSearchTerm(e.target.value)}
                  placeholder="Buscar por nombre, apellidos, familia o código..."
                  className="w-full pl-10 pr-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35 text-xs"
                />
              </div>

              <div className="flex flex-wrap gap-2">
                {[
                  { id: "all", label: "Todos" },
                  { id: "attending", label: "Asisten" },
                  { id: "not_attending", label: "No asisten" },
                  { id: "allergies", label: "Con alergias/dieta" }
                ].map((f) => (
                  <button
                    type="button"
                    key={f.id}
                    onClick={() => setStatusFilter(f.id)}
                    className={`px-3 py-1.5 rounded-xl text-xs font-semibold border ${
                      statusFilter === f.id
                        ? "bg-[#6B7B5E] text-white border-[#6B7B5E]"
                        : "bg-[#FAF8F5] text-[#5C5B57] border-[#C5A46D]/30"
                    }`}
                  >
                    {f.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-[#F2ECE4] text-[#4F5D44] uppercase tracking-wider">
                    <th className="p-4">Persona</th>
                    <th className="p-4">Estado</th>
                    <th className="p-4">Grupo / Rol</th>
                    <th className="p-4">Alimentación</th>
                    <th className="p-4">Dedicatoria</th>
                    <th className="p-4">Actualización</th>
                    <th className="p-4 text-right">Acciones</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#F2ECE4]">
                  {filteredGuests.length === 0 ? (
                    <tr>
                      <td colSpan="7" className="p-8 text-center text-[#7A7872]">
                        No hay registros que coincidan con el filtro.
                      </td>
                    </tr>
                  ) : (
                    filteredGuests.map((g) => (
                      <tr key={g.id} className="hover:bg-[#FAF8F5]">
                        <td className="p-4">
                          <div className="font-bold text-[#2C2C2A] text-sm">
                            {g.firstName} {g.lastName}
                          </div>
                          <div className="text-[11px] text-[#7A7872]">
                            {g.phone && <span>{g.phone} · </span>}
                            {g.email && <span>{g.email}</span>}
                          </div>
                          <span className="inline-block mt-1 font-mono text-[10px] bg-[#F2ECE4] px-2 py-0.5 rounded text-[#8C6D3F]">
                            {g.editCode}
                          </span>
                        </td>
                        <td className="p-4">
                          {g.attending ? (
                            <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-emerald-100 text-emerald-800 font-semibold">
                              <Check className="w-3 h-3" /> Asiste
                            </span>
                          ) : (
                            <span className="inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-neutral-200 text-neutral-700 font-semibold">
                              <X className="w-3 h-3" /> No asiste
                            </span>
                          )}
                        </td>
                        <td className="p-4">
                          <div className="font-medium">{g.groupName}</div>
                          <div className="text-[11px] text-[#8C6D3F]">
                            {g.isPrimary
                              ? `Titular (+${g.companionsCount || 0} acomp.)`
                              : "Acompañante"}
                          </div>
                        </td>
                        <td className="p-4 max-w-xs">
                          {!g.attending ? (
                            <span className="text-neutral-400">-</span>
                          ) : (
                            <div className="space-y-0.5">
                              {g.hasAllergy && (
                                <span className="block text-red-700 font-semibold">
                                  Alergia: {g.allergiesDetail}
                                </span>
                              )}
                              {g.hasIntolerance && (
                                <span className="block text-amber-800 font-semibold">
                                  Intol.: {g.intolerancesDetail}
                                </span>
                              )}
                              {g.dietType && g.dietType !== "Ninguna" && (
                                <span className="block text-[#4F5D44]">
                                  Dieta: {g.dietType === "Otra" ? g.dietOtherDetail : g.dietType}
                                </span>
                              )}
                              {!g.hasAllergy &&
                                !g.hasIntolerance &&
                                (!g.dietType || g.dietType === "Ninguna") && (
                                  <span className="text-neutral-500">Estándar</span>
                                )}
                            </div>
                          )}
                        </td>
                        <td className="p-4 max-w-xs text-[11px] text-[#5C5B57]">
                          {g.dedication || "-"}
                        </td>
                        <td className="p-4 text-[11px] text-[#7A7872]">
                          <div>Reg: {formatDateTimeES(g.createdAt)}</div>
                          <div>Mod: {formatDateTimeES(g.updatedAt)}</div>
                        </td>
                        <td className="p-4 text-right space-x-1">
                          <button
                            type="button"
                            onClick={() => onEditGroup(g.editCode)}
                            className="p-2 rounded-lg bg-[#F2ECE4] hover:bg-[#C5A46D]/30 text-[#4F5D44]"
                            title="Editar respuesta"
                          >
                            <Edit3 className="w-3.5 h-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteGuest(g.id)}
                            className="p-2 rounded-lg bg-red-50 hover:bg-red-100 text-red-600"
                            title="Eliminar registro"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* PESTAÑA 3: GOOGLE SHEETS (5 HOJAS) */}
        {adminTab === "sheets" && (
          <div className="space-y-6">
            <div className="bg-[#FFFDF9] p-6 rounded-3xl border border-[#6B7B5E]/35 shadow-sm space-y-4">
              <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                <div>
                  <span className="inline-flex items-center gap-1.5 text-xs font-bold uppercase tracking-wider text-[#6B7B5E]">
                    <RefreshCw className="w-3.5 h-3.5" /> Sincronización con Google Sheets (5 Hojas)
                  </span>
                  <h3 className="font-serif-editorial text-3xl text-[#2C2C2A] mt-1">
                    Hoja de Cálculo Privada Conectada
                  </h3>
                  <p className="text-xs sm:text-sm text-[#5C5B57] mt-1">
                    Cada confirmación o modificación actualiza las 5 hojas automáticamente sin duplicados.
                  </p>
                </div>

                <div className="flex flex-wrap gap-2">
                  <button
                    type="button"
                    onClick={() => setShowScriptHelp(!showScriptHelp)}
                    className="px-4 py-2.5 rounded-xl bg-[#F2ECE4] hover:bg-[#e7dfd4] text-xs font-semibold text-[#4F5D44]"
                  >
                    {showScriptHelp ? "Ocultar script" : "Código Google Apps Script"}
                  </button>
                  <button
                    type="button"
                    onClick={onExportWorkbook}
                    className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold"
                  >
                    <Download className="w-4 h-4" />
                    Descargar Archivo (5 Hojas)
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 lg:grid-cols-3 gap-3 items-end pt-2">
                <div className="lg:col-span-2">
                  <label className="block text-xs font-semibold text-[#5C5B57] mb-1">
                    URL Webhook de Google Apps Script (Web App URL)
                  </label>
                  <input
                    type="url"
                    value={editableConfig.googleSheetsWebhookUrl || ""}
                    onChange={(e) =>
                      setEditableConfig({ ...editableConfig, googleSheetsWebhookUrl: e.target.value })
                    }
                    placeholder="https://script.google.com/macros/s/TU_ID/exec"
                    className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/40 text-xs"
                  />
                </div>
                <button
                  type="button"
                  onClick={() => onSaveConfig(editableConfig)}
                  className="px-5 py-2.5 rounded-xl bg-[#2C2C2A] hover:bg-black text-white text-xs font-semibold"
                >
                  Guardar URL de Google Sheets
                </button>
              </div>

              {config.lastSheetsSync && (
                <p className="text-[11px] text-[#6B7B5E]">
                  Última sincronización: {formatDateTimeES(config.lastSheetsSync)}
                </p>
              )}

              {showScriptHelp && (
                <div className="bg-[#2C2C2A] text-neutral-100 p-4 rounded-2xl space-y-2">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold text-[#C5A46D]">
                      Pega este código en Extensiones &gt; Apps Script de tu Google Sheet
                    </span>
                    <button
                      type="button"
                      onClick={() => navigator.clipboard?.writeText(GOOGLE_APPS_SCRIPT_CODE)}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white/10 hover:bg-white/20 text-[11px]"
                    >
                      <Copy className="w-3 h-3" /> Copiar
                    </button>
                  </div>
                  <pre className="text-[11px] overflow-x-auto max-h-60 p-2 leading-relaxed">
                    {GOOGLE_APPS_SCRIPT_CODE}
                  </pre>
                </div>
              )}
            </div>

            {/* Vista previa de las 5 hojas */}
            <div className="bg-[#FFFDF9] rounded-3xl border border-[#C5A46D]/30 shadow-sm overflow-hidden">
              <div className="bg-[#F2ECE4] px-4 py-3 border-b border-[#C5A46D]/25 flex flex-wrap gap-2">
                {[
                  { id: 1, name: "1. RESUMEN GENERAL" },
                  { id: 2, name: "2. LISTA DE INVITADOS" },
                  { id: 3, name: "3. ALERGIAS E INTOLERANCIAS" },
                  { id: 4, name: "4. DETALLES DE ASISTENCIA" },
                  { id: 5, name: "5. DEDICATORIAS Y OBSERVACIONES" }
                ].map((sheet) => (
                  <button
                    type="button"
                    key={sheet.id}
                    onClick={() => setActiveSheetPreview(sheet.id)}
                    className={`px-3.5 py-2 rounded-xl text-xs font-bold transition-all ${
                      activeSheetPreview === sheet.id
                        ? "bg-[#6B7B5E] text-white shadow-sm"
                        : "bg-[#FFFDF9] text-[#5C5B57] hover:bg-white"
                    }`}
                  >
                    {sheet.name}
                  </button>
                ))}
              </div>

              <div className="p-5 overflow-x-auto">
                {activeSheetPreview === 1 && (
                  <table className="w-full text-xs text-left border-collapse">
                    <thead>
                      <tr className="bg-[#6B7B5E] text-white">
                        <th className="p-3">Métrica</th>
                        <th className="p-3">Valor</th>
                        <th className="p-3">Detalle</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F2ECE4]">
                      <tr>
                        <td className="p-3 font-semibold">Total de invitados registrados</td>
                        <td className="p-3 font-bold">{stats.totalRegistered}</td>
                        <td className="p-3">Titulares + acompañantes</td>
                      </tr>
                      <tr>
                        <td className="p-3 font-semibold">Total de personas que asistirán</td>
                        <td className="p-3 font-bold text-emerald-700">{stats.attendingCount}</td>
                        <td className="p-3">Asistencia confirmada</td>
                      </tr>
                      <tr>
                        <td className="p-3 font-semibold">Total de personas que no asistirán</td>
                        <td className="p-3 font-bold">{stats.notAttendingCount}</td>
                        <td className="p-3">No podrán asistir</td>
                      </tr>
                      <tr>
                        <td className="p-3 font-semibold">Total de acompañantes</td>
                        <td className="p-3 font-bold">{stats.companionsCount}</td>
                        <td className="p-3">Registrados individualmente</td>
                      </tr>
                      <tr>
                        <td className="p-3 font-semibold">Personas con alergias o dieta especial</td>
                        <td className="p-3 font-bold text-amber-700">
                          {stats.dietaryAlertsCount}
                        </td>
                        <td className="p-3">Requieren menú adaptado</td>
                      </tr>
                    </tbody>
                  </table>
                )}

                {activeSheetPreview === 2 && (
                  <table className="w-full text-xs text-left border-collapse">
                    <thead>
                      <tr className="bg-[#6B7B5E] text-white">
                        <th className="p-3">Nombre</th>
                        <th className="p-3">Apellidos</th>
                        <th className="p-3">Teléfono</th>
                        <th className="p-3">Correo</th>
                        <th className="p-3">Estado</th>
                        <th className="p-3">Grupo / Rol</th>
                        <th className="p-3">Nº Acomp.</th>
                        <th className="p-3">Registro</th>
                        <th className="p-3">Modificación</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F2ECE4]">
                      {guests.map((g) => (
                        <tr key={g.id}>
                          <td className="p-3 font-medium">{g.firstName}</td>
                          <td className="p-3">{g.lastName}</td>
                          <td className="p-3">{g.phone || "-"}</td>
                          <td className="p-3">{g.email || "-"}</td>
                          <td className="p-3 font-semibold">
                            {g.attending ? "Asiste" : "No asiste"}
                          </td>
                          <td className="p-3">
                            {g.groupName} ({g.isPrimary ? "Titular" : "Acompañante"})
                          </td>
                          <td className="p-3">{g.isPrimary ? g.companionsCount : 0}</td>
                          <td className="p-3">{formatDateTimeES(g.createdAt)}</td>
                          <td className="p-3">{formatDateTimeES(g.updatedAt)}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}

                {activeSheetPreview === 3 && (
                  <table className="w-full text-xs text-left border-collapse">
                    <thead>
                      <tr className="bg-[#6B7B5E] text-white">
                        <th className="p-3">Nombre de cada persona</th>
                        <th className="p-3">Alergias</th>
                        <th className="p-3">Intolerancias</th>
                        <th className="p-3">Tipo de alimentación</th>
                        <th className="p-3">Otras necesidades</th>
                        <th className="p-3">Grupo</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F2ECE4]">
                      {guests
                        .filter((g) => g.attending)
                        .map((g) => (
                          <tr key={g.id}>
                            <td className="p-3 font-semibold">
                              {g.firstName} {g.lastName}
                            </td>
                            <td className="p-3">{g.hasAllergy ? g.allergiesDetail : "No"}</td>
                            <td className="p-3">
                              {g.hasIntolerance ? g.intolerancesDetail : "No"}
                            </td>
                            <td className="p-3">
                              {g.dietType === "Otra" ? g.dietOtherDetail : g.dietType}
                            </td>
                            <td className="p-3">{g.specialDietaryNeeds || "-"}</td>
                            <td className="p-3">{g.groupName}</td>
                          </tr>
                        ))}
                    </tbody>
                  </table>
                )}

                {activeSheetPreview === 4 && (
                  <table className="w-full text-xs text-left border-collapse">
                    <thead>
                      <tr className="bg-[#6B7B5E] text-white">
                        <th className="p-3">Nombre Completo</th>
                        <th className="p-3">Rol</th>
                        <th className="p-3">Grupo</th>
                        <th className="p-3">Confirmación</th>
                        <th className="p-3">Código</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F2ECE4]">
                      {guests.map((g) => (
                        <tr key={g.id}>
                          <td className="p-3 font-semibold">
                            {g.firstName} {g.lastName}
                          </td>
                          <td className="p-3">{g.isPrimary ? "Titular" : "Acompañante"}</td>
                          <td className="p-3">{g.groupName}</td>
                          <td className="p-3">
                            {g.attending ? "Sí, allí estaré" : "No podré asistir"}
                          </td>
                          <td className="p-3 font-mono">{g.editCode}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}

                {activeSheetPreview === 5 && (
                  <table className="w-full text-xs text-left border-collapse">
                    <thead>
                      <tr className="bg-[#6B7B5E] text-white">
                        <th className="p-3">Nombre del invitado</th>
                        <th className="p-3">Estado</th>
                        <th className="p-3">Dedicatoria</th>
                        <th className="p-3">Observaciones</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#F2ECE4]">
                      {guests
                        .filter((g) => g.isPrimary)
                        .map((g) => (
                          <tr key={g.id}>
                            <td className="p-3 font-semibold">
                              {g.firstName} {g.lastName}
                            </td>
                            <td className="p-3">{g.attending ? "Asiste" : "No asiste"}</td>
                            <td className="p-3">{g.dedication || "-"}</td>
                            <td className="p-3">{g.specialDietaryNeeds || "-"}</td>
                          </tr>
                        ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
          </div>
        )}

        {/* PESTAÑA 4: CONFIGURACIÓN EDITABLE DE LA BODA */}
        {adminTab === "settings" && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              onSaveConfig(editableConfig);
            }}
            className="bg-[#FFFDF9] p-6 sm:p-8 rounded-3xl border border-[#C5A46D]/25 shadow-sm space-y-6"
          >
            <div className="flex items-center justify-between border-b border-[#F2ECE4] pb-4">
              <div>
                <h3 className="font-serif-editorial text-3xl text-[#2C2C2A]">
                  Configuración de la Boda
                </h3>
                <p className="text-xs text-[#5C5B57]">
                  Personaliza nombres, fecha, ubicaciones, aviso solo adultos y teléfonos.
                </p>
              </div>
              <button
                type="submit"
                className="px-6 py-3 rounded-full bg-[#6B7B5E] hover:bg-[#4F5D44] text-white text-xs font-semibold uppercase tracking-wider shadow-sm"
              >
                Guardar Cambios
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-5 text-xs">
              <div>
                <label className="block font-semibold text-[#5C5B57] mb-1">Nombres de los Novios</label>
                <input
                  type="text"
                  value={editableConfig.coupleNames}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, coupleNames: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>
              <div>
                <label className="block font-semibold text-[#5C5B57] mb-1">
                  Fecha y Hora (Cuenta atrás)
                </label>
                <input
                  type="datetime-local"
                  value={(editableConfig.weddingDate || "").slice(0, 16)}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, weddingDate: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>
              <div>
                <label className="block font-semibold text-[#5C5B57] mb-1">Texto de Fecha</label>
                <input
                  type="text"
                  value={editableConfig.dateDisplay}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, dateDisplay: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>
              <div>
                <label className="block font-semibold text-[#5C5B57] mb-1">
                  Fecha límite RSVP
                </label>
                <input
                  type="text"
                  value={editableConfig.rsvpDeadline}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, rsvpDeadline: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>
              <div className="md:col-span-2">
                <label className="block font-semibold text-[#5C5B57] mb-1">Frase Romántica</label>
                <input
                  type="text"
                  value={editableConfig.heroQuote}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, heroQuote: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>
              <div className="md:col-span-2">
                <label className="block font-semibold text-[#5C5B57] mb-1">
                  URL Fotografía de Portada
                </label>
                <input
                  type="url"
                  value={editableConfig.heroImage}
                  onChange={(e) =>
                    setEditableConfig({ ...editableConfig, heroImage: e.target.value })
                  }
                  className="w-full px-4 py-2.5 rounded-xl bg-[#FAF8F5] border border-[#C5A46D]/35"
                />
              </div>

              {/* Ubicación 1: Iglesia */}
              <div className="md:col-span-2 bg-[#FAF8F5] p-5 rounded-2xl border border-[#C5A46D]/30 space-y-4">
                <h4 className="font-serif-editorial text-2xl text-[#4F5D44]">
                  Ubicación 1: Ceremonia / Iglesia
                </h4>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <label className="block font-semibold mb-1">Título</label>
                    <input
                      type="text"
                      value={editableConfig.churchTitle}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, churchTitle: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Hora</label>
                    <input
                      type="text"
                      value={editableConfig.churchTime}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, churchTime: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Nombre del lugar</label>
                    <input
                      type="text"
                      value={editableConfig.churchName}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, churchName: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Dirección completa</label>
                    <input
                      type="text"
                      value={editableConfig.churchAddress}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, churchAddress: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label className="block font-semibold mb-1">Enlace Google Maps</label>
                    <input
                      type="url"
                      value={editableConfig.churchMapsUrl}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, churchMapsUrl: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                </div>
              </div>

              {/* Ubicación 2: Finca */}
              <div className="md:col-span-2 bg-[#FAF8F5] p-5 rounded-2xl border border-[#C5A46D]/30 space-y-4">
                <h4 className="font-serif-editorial text-2xl text-[#4F5D44]">
                  Ubicación 2: Celebración / Finca
                </h4>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div>
                    <label className="block font-semibold mb-1">Título</label>
                    <input
                      type="text"
                      value={editableConfig.venueTitle}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, venueTitle: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Hora</label>
                    <input
                      type="text"
                      value={editableConfig.venueTime}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, venueTime: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Nombre de la finca</label>
                    <input
                      type="text"
                      value={editableConfig.venueName}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, venueName: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Dirección completa</label>
                    <input
                      type="text"
                      value={editableConfig.venueAddress}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, venueAddress: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div className="md:col-span-2">
                    <label className="block font-semibold mb-1">Enlace Google Maps</label>
                    <input
                      type="url"
                      value={editableConfig.venueMapsUrl}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, venueMapsUrl: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                </div>
              </div>

              {/* Aviso solo adultos y teléfonos */}
              <div className="md:col-span-2 bg-[#FAF8F5] p-5 rounded-2xl border border-[#C5A46D]/30 space-y-4">
                <h4 className="font-serif-editorial text-2xl text-[#4F5D44]">
                  Aviso Solo Adultos y Teléfonos de Contacto
                </h4>
                <div>
                  <label className="block font-semibold mb-1">Mensaje boda solo adultos</label>
                  <textarea
                    rows="2"
                    value={editableConfig.adultsOnlyMessage}
                    onChange={(e) =>
                      setEditableConfig({ ...editableConfig, adultsOnlyMessage: e.target.value })
                    }
                    className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                  />
                </div>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                  <div>
                    <label className="block font-semibold mb-1">Nombre Contacto 1</label>
                    <input
                      type="text"
                      value={editableConfig.contactName1}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, contactName1: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Teléfono Contacto 1</label>
                    <input
                      type="text"
                      value={editableConfig.contactPhone1}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, contactPhone1: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Nombre Contacto 2</label>
                    <input
                      type="text"
                      value={editableConfig.contactName2}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, contactName2: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                  <div>
                    <label className="block font-semibold mb-1">Teléfono Contacto 2</label>
                    <input
                      type="text"
                      value={editableConfig.contactPhone2}
                      onChange={(e) =>
                        setEditableConfig({ ...editableConfig, contactPhone2: e.target.value })
                      }
                      className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                    />
                  </div>
                </div>
              </div>

              {/* Credenciales privadas */}
              <div className="md:col-span-2 grid grid-cols-1 sm:grid-cols-2 gap-4 bg-[#F2ECE4] p-4 rounded-2xl border border-[#C5A46D]/35">
                <div>
                  <label className="block font-semibold text-[#4F5D44] mb-1">
                    Usuario Acceso Novios
                  </label>
                  <input
                    type="text"
                    value={editableConfig.adminUser}
                    onChange={(e) =>
                      setEditableConfig({ ...editableConfig, adminUser: e.target.value })
                    }
                    className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                  />
                </div>
                <div>
                  <label className="block font-semibold text-[#4F5D44] mb-1">
                    Contraseña Acceso Novios
                  </label>
                  <input
                    type="text"
                    value={editableConfig.adminPass}
                    onChange={(e) =>
                      setEditableConfig({ ...editableConfig, adminPass: e.target.value })
                    }
                    className="w-full px-3.5 py-2 rounded-xl bg-white border border-[#C5A46D]/35"
                  />
                </div>
              </div>
            </div>
          </form>
        )}
      </main>
    </div>
  );
}

export default App;