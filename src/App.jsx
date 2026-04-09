import { useEffect, useRef, useState } from "react";
import {
  AlertCircle,
  Calendar,
  CheckCircle2,
  Download,
  Eye,
  FileText,
  Hash,
  Layers,
  Loader2,
  MapPin,
  User,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Card, CardContent } from "@/components/ui/card";
import { Badge } from "@/components/ui/badge";
import { Separator } from "@/components/ui/separator";

// ─── Konstantalar ───────────────────────────────────────────────────────────

const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const PREPARED_ITEMS_STORAGE_KEY = "forword:prepared-items";
const LEGACY_DAILY_LIMIT_STORAGE_KEY = "forword:daily-limit";
const PREPARED_ITEMS_DB_NAME = "forword";
const PREPARED_ITEMS_DB_VERSION = 1;
const PREPARED_ITEMS_DB_STORE_NAME = "prepared-items";

// ─── Yagona shablon konfiguratsiyasi ─────────────────────────────────────────

const TEMPLATE_CONFIG = {
  id: "asaka-hududgaz",
  sectionLabel: "Hujjat",
  title: "Asaka tuman Hududgaz javobi",
  templatePath: "/template3.docx",
  downloadPrefix: "javob",
  requestNumberSuffix: "26",
  placeholders: {
    districtName: "Asaka",
    mfyName: "Mirzaobod",
    streetName: "A.Qoraboyev",
    houseNumber: "5",
    applicantName: "Abdurahmonov Kozimjonga",
    requestDate: "02.04.2026",
    requestNumber: "190715",
  },
  matches: {
    districtName: "Asaka tuman",
    mfyName: "Mirzaobod",
    streetName: "A.Qoraboyev",
    houseNumber: "5-uyda",
    applicantName: "Abdurahmonov Kozimjonga",
    datePhrase: "02-apreldagi",
    requestNumber: "190715/26",
  },
};

const FIELD_DEFINITIONS = [
  { name: "districtName",  label: "Tuman nomi",             icon: MapPin,   type: "text" },
  { name: "mfyName",       label: "MFY nomi",               icon: MapPin,   type: "text" },
  { name: "streetName",    label: "Ko'cha nomi",             icon: MapPin,   type: "text" },
  { name: "houseNumber",   label: "Uy raqami",              icon: Hash,     type: "text", inputMode: "numeric" },
  { name: "applicantName", label: "Fuqaro familya va ismi", icon: User,     type: "text" },
  {
    name: "requestDate",
    label: "Sana",
    icon: Calendar,
    hint: "Format: kun.oy.yil",
    inputMode: "numeric",
    type: "text",
  },
  {
    name: "requestNumber",
    label: "Murojaat raqami",
    icon: Hash,
    hint: "/26 avtomatik qo'shiladi",
    type: "text",
  },
];

const EMPTY_FORM = {
  districtName: "",
  mfyName: "",
  streetName: "",
  houseNumber: "",
  applicantName: "",
  requestDate: "",
  requestNumber: "",
};

const MONTH_NAMES = [
  "yanvar","fevral","mart","aprel","may","iyun",
  "iyul","avgust","sentyabr","oktyabr","noyabr","dekabr",
];

// ─── Yordamchi funksiyalar ────────────────────────────────────────────────────

function waitForGlobals(names, timeoutMs = 12000) {
  return new Promise((resolve, reject) => {
    const startedAt = Date.now();
    function check() {
      const missing = names.filter((n) => typeof window[n] === "undefined");
      if (missing.length === 0) { resolve(); return; }
      if (Date.now() - startedAt > timeoutMs) {
        reject(new Error(`Kutubxonalar yuklanmadi: ${missing.join(", ")}`));
        return;
      }
      window.setTimeout(check, 80);
    }
    check();
  });
}

function formatDateDigits(value) {
  const digits = String(value || "").replace(/\D/g, "").slice(0, 8);
  const parts = [];
  if (digits.length > 0) parts.push(digits.slice(0, 2));
  if (digits.length > 2) parts.push(digits.slice(2, 4));
  if (digits.length > 4) parts.push(digits.slice(4, 8));
  return parts.join(".");
}

function parseRequestDate(rawValue) {
  const value = String(rawValue || "").trim();
  if (!value) return null;
  let day, month, year;
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    [year, month, day] = value.split("-").map(Number);
  } else {
    const normalized = value.replace(/[\/\-]/g, ".");
    const match = normalized.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (!match) return null;
    day = Number(match[1]); month = Number(match[2]); year = Number(match[3]);
  }
  const parsed = new Date(Date.UTC(year, month - 1, day));
  const isValid =
    parsed.getUTCFullYear() === year &&
    parsed.getUTCMonth() === month - 1 &&
    parsed.getUTCDate() === day;
  return isValid ? { day, month, year } : null;
}

function formatDateShort(rawValue) {
  const parsed = parseRequestDate(rawValue);
  if (!parsed) throw new Error("Sana formati noto'g'ri. Masalan: 02.04.2026");
  return `${String(parsed.day).padStart(2, "0")}-${MONTH_NAMES[parsed.month - 1]}dagi`;
}

function normalizeTemplateText(value) {
  return String(value || "").replace(/вЂ/g, "\u2018").replace(/вЂ™/g, "\u2019");
}

function buildDownloadName(baseValue, fallbackValue) {
  return `${(baseValue || fallbackValue).toLowerCase().replace(/[^a-z0-9]+/gi, "-").replace(/^-+|-+$/g, "") || fallbackValue}-tayyor.docx`;
}

function blobToDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(String(reader.result || ""));
    reader.onerror = () => reject(new Error("Blob o'qilmadi"));
    reader.readAsDataURL(blob);
  });
}

async function dataUrlToBlob(dataUrl) {
  const response = await fetch(dataUrl);
  return response.blob();
}

async function serializePreparedItems(preparedItems) {
  return Promise.all(
    preparedItems.map(async (item) => ({
      fileName: item.fileName, id: item.id, sectionLabel: item.sectionLabel,
      summary: item.summary, templateId: item.templateId, title: item.title,
      blobDataUrl: await blobToDataUrl(item.blob),
    })),
  );
}

async function deserializePreparedItems(serializedItems) {
  return Promise.all(
    serializedItems.map(async (item) => ({
      blob: await dataUrlToBlob(item.blobDataUrl),
      fileName: item.fileName, id: item.id, sectionLabel: item.sectionLabel,
      summary: item.summary, templateId: item.templateId, title: item.title,
    })),
  );
}

function normalizePreparedItem(item) {
  if (!item || !(item.blob instanceof Blob)) return null;
  const normalizedId = String(item.id || "").trim();
  if (!normalizedId) return null;
  return {
    blob: item.blob,
    fileName: String(item.fileName || "hujjat-tayyor.docx"),
    id: normalizedId,
    sectionLabel: String(item.sectionLabel || ""),
    summary: String(item.summary || ""),
    templateId: String(item.templateId || ""),
    title: String(item.title || ""),
  };
}

function canUseIndexedDb() {
  return typeof window !== "undefined" && typeof window.indexedDB !== "undefined";
}

function openPreparedItemsDb() {
  return new Promise((resolve, reject) => {
    if (!canUseIndexedDb()) { reject(new Error("IndexedDB mavjud emas")); return; }
    const request = window.indexedDB.open(PREPARED_ITEMS_DB_NAME, PREPARED_ITEMS_DB_VERSION);
    request.onupgradeneeded = () => {
      const database = request.result;
      if (!database.objectStoreNames.contains(PREPARED_ITEMS_DB_STORE_NAME)) {
        database.createObjectStore(PREPARED_ITEMS_DB_STORE_NAME, { keyPath: "id" });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("IndexedDB ochilmadi"));
  });
}

async function writePreparedItemsToIndexedDb(preparedItems) {
  const database = await openPreparedItemsDb();
  const normalizedItems = preparedItems.map((item) => normalizePreparedItem(item)).filter(Boolean);
  try {
    await new Promise((resolve, reject) => {
      const transaction = database.transaction(PREPARED_ITEMS_DB_STORE_NAME, "readwrite");
      const store = transaction.objectStore(PREPARED_ITEMS_DB_STORE_NAME);
      store.clear();
      normalizedItems.forEach((item) => { store.put(item); });
      transaction.oncomplete = () => resolve();
      transaction.onerror = () => reject(transaction.error || new Error("IndexedDBga yozib bo'lmadi"));
      transaction.onabort = () => reject(transaction.error || new Error("IndexedDB yozuvi bekor qilindi"));
    });
  } finally {
    database.close();
  }
}

async function readPreparedItemsFromIndexedDb() {
  const database = await openPreparedItemsDb();
  try {
    const items = await new Promise((resolve, reject) => {
      const transaction = database.transaction(PREPARED_ITEMS_DB_STORE_NAME, "readonly");
      const store = transaction.objectStore(PREPARED_ITEMS_DB_STORE_NAME);
      const request = store.getAll();
      request.onsuccess = () => resolve(Array.isArray(request.result) ? request.result : []);
      request.onerror = () => reject(request.error || new Error("IndexedDBdan o'qib bo'lmadi"));
      transaction.onabort = () => reject(transaction.error || new Error("IndexedDB o'qish bekor qilindi"));
    });
    return items.map((item) => normalizePreparedItem(item)).filter(Boolean);
  } finally {
    database.close();
  }
}

async function hydratePreparedItemsFromStorage() {
  if (typeof window === "undefined") return [];
  if (canUseIndexedDb()) {
    try {
      const indexedDbItems = await readPreparedItemsFromIndexedDb();
      if (indexedDbItems.length) {
        window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
        return indexedDbItems;
      }
    } catch (_) {}
  }
  const rawValue = window.localStorage.getItem(PREPARED_ITEMS_STORAGE_KEY);
  if (!rawValue) return [];
  const parsedItems = JSON.parse(rawValue);
  if (!Array.isArray(parsedItems)) {
    window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
    return [];
  }
  const restoredItems = (await deserializePreparedItems(parsedItems))
    .map((item) => normalizePreparedItem(item)).filter(Boolean);
  if (canUseIndexedDb()) {
    try {
      await writePreparedItemsToIndexedDb(restoredItems);
      window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
    } catch (_) {}
  }
  return restoredItems;
}

async function persistPreparedItemsToStorage(preparedItems) {
  if (typeof window === "undefined") return;
  const normalizedItems = preparedItems.map((item) => normalizePreparedItem(item)).filter(Boolean);
  if (canUseIndexedDb()) {
    try {
      await writePreparedItemsToIndexedDb(normalizedItems);
      window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
      return;
    } catch (_) {}
  }
  if (!normalizedItems.length) {
    window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
    return;
  }
  const serializedItems = await serializePreparedItems(normalizedItems);
  window.localStorage.setItem(PREPARED_ITEMS_STORAGE_KEY, JSON.stringify(serializedItems));
}

// ─── Shablon almashtirish ─────────────────────────────────────────────────────

function getReplacementMap(formValues) {
  const { matches, placeholders } = TEMPLATE_CONFIG;
  const effectiveDate = formValues.requestDate || placeholders.requestDate;
  const effectiveReqNum = formValues.requestNumber || placeholders.requestNumber;
  const effectiveHouse = formValues.houseNumber || placeholders.houseNumber;
  const effectiveDistrict = formValues.districtName || placeholders.districtName;
  return [
    [matches.districtName, `${effectiveDistrict} tuman`],
    [matches.mfyName, formValues.mfyName || placeholders.mfyName],
    [matches.streetName, formValues.streetName || placeholders.streetName],
    [matches.houseNumber, `${effectiveHouse}-uyda`],
    [matches.applicantName, formValues.applicantName || placeholders.applicantName],
    [matches.datePhrase, formatDateShort(effectiveDate)],
    [matches.requestNumber, `${effectiveReqNum}/${TEMPLATE_CONFIG.requestNumberSuffix}`],
  ];
}

// ─── DOCX qayta ishlash ───────────────────────────────────────────────────────

function collectTextNodes(xmlDocument) {
  const nodes = Array.from(xmlDocument.getElementsByTagNameNS(WORD_NS, "t"));
  let cursor = 0;
  return nodes.map((node) => {
    const text = node.textContent || "";
    const entry = { end: cursor + text.length, node, start: cursor, text };
    cursor += text.length;
    return entry;
  });
}

function replaceTextAcrossRuns(xmlDocument, searchText, replacementText, forcedMatchIndex = null) {
  const textNodes = collectTextNodes(xmlDocument);
  const fullText = textNodes.map((e) => e.text).join("");
  const matchIndex = forcedMatchIndex === null ? fullText.indexOf(searchText) : forcedMatchIndex;
  if (matchIndex === -1) return false;
  const matchEnd = matchIndex + searchText.length;
  const affected = textNodes.filter((e) => e.start < matchEnd && e.end > matchIndex);
  if (!affected.length) throw new Error(`Text range topilmadi: ${searchText}`);
  const first = affected[0];
  const last = affected[affected.length - 1];
  const prefix = first.text.slice(0, Math.max(0, matchIndex - first.start));
  const suffix = last.text.slice(Math.max(0, matchEnd - last.start));
  if (first === last) { first.node.textContent = `${prefix}${replacementText}${suffix}`; return true; }
  first.node.textContent = `${prefix}${replacementText}`;
  for (let i = 1; i < affected.length - 1; i += 1) affected[i].node.textContent = "";
  last.node.textContent = suffix;
  return true;
}

function replaceAllOccurrences(xmlDocument, searchText, replacementText) {
  if (searchText === replacementText) return;
  const textNodes = collectTextNodes(xmlDocument);
  const fullText = textNodes.map((e) => e.text).join("");
  const matchIndexes = [];
  let cursor = 0;
  while (cursor <= fullText.length) {
    const foundIndex = fullText.indexOf(searchText, cursor);
    if (foundIndex === -1) break;
    matchIndexes.push(foundIndex);
    cursor = foundIndex + searchText.length;
  }
  if (!matchIndexes.length) throw new Error(`Template text topilmadi: ${searchText}`);
  for (let i = matchIndexes.length - 1; i >= 0; i -= 1) {
    replaceTextAcrossRuns(xmlDocument, searchText, replacementText, matchIndexes[i]);
  }
}

function updateDocumentXml(xmlSource, replacementMap) {
  const parser = new DOMParser();
  const xmlDocument = parser.parseFromString(xmlSource, "application/xml");
  const parseError = xmlDocument.getElementsByTagName("parsererror")[0];
  if (parseError) throw new Error("document.xml parse bo'lmadi");
  for (const [rawSearch, rawReplace] of replacementMap) {
    replaceAllOccurrences(xmlDocument, normalizeTemplateText(rawSearch), normalizeTemplateText(rawReplace));
  }
  let serialized = new XMLSerializer().serializeToString(xmlDocument);
  serialized = serialized.replace(/^\uFEFF/, "").replace(/^<\?xml[^>]*\?>\s*/i, "");
  if (/^\uFEFF?\s*<\?xml/i.test(xmlSource)) serialized = `${XML_DECLARATION}\n${serialized}`;
  return serialized;
}

async function buildDocxBlob(templateBuffer, formValues) {
  const workingBuffer = templateBuffer.slice(0);
  const zip = await window.JSZip.loadAsync(workingBuffer);
  const documentXml = await zip.file("word/document.xml").async("string");
  zip.file("word/document.xml", updateDocumentXml(documentXml, getReplacementMap(formValues)));
  return zip.generateAsync({
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    type: "blob",
  });
}

function parseDocumentXml(xmlSource) {
  const parser = new DOMParser();
  const xmlDocument = parser.parseFromString(xmlSource, "application/xml");
  if (xmlDocument.getElementsByTagName("parsererror")[0]) throw new Error("document.xml parse bo'lmadi");
  return xmlDocument;
}

function createPageBreakParagraph(xmlDocument) {
  const paragraph = xmlDocument.createElementNS(WORD_NS, "w:p");
  const run = xmlDocument.createElementNS(WORD_NS, "w:r");
  const breakNode = xmlDocument.createElementNS(WORD_NS, "w:br");
  breakNode.setAttributeNS(WORD_NS, "w:type", "page");
  run.append(breakNode);
  paragraph.append(run);
  return paragraph;
}

async function mergePreparedDocuments(preparedItems) {
  if (!preparedItems.length) throw new Error("Birlashtirish uchun kamida bitta hujjat kerak");
  const masterBuffer = await preparedItems[0].blob.arrayBuffer();
  const masterZip = await window.JSZip.loadAsync(masterBuffer);
  const masterDocumentXml = await masterZip.file("word/document.xml").async("string");
  const masterDocument = parseDocumentXml(masterDocumentXml);
  const masterBody = masterDocument.getElementsByTagNameNS(WORD_NS, "body")[0];
  while (masterBody.firstChild) masterBody.removeChild(masterBody.firstChild);
  for (let index = 0; index < preparedItems.length; index += 1) {
    const itemBuffer = await preparedItems[index].blob.arrayBuffer();
    const itemZip = await window.JSZip.loadAsync(itemBuffer);
    const itemDocumentXml = await itemZip.file("word/document.xml").async("string");
    const itemDocument = parseDocumentXml(itemDocumentXml);
    const itemBody = itemDocument.getElementsByTagNameNS(WORD_NS, "body")[0];
    const bodyChildren = Array.from(itemBody.childNodes).filter((n) => n.nodeType === Node.ELEMENT_NODE);
    const sectionProperties = bodyChildren.find((n) => n.localName === "sectPr");
    bodyChildren.forEach((node) => {
      if (node.localName === "sectPr") return;
      masterBody.append(masterDocument.importNode(node, true));
    });
    if (index < preparedItems.length - 1) masterBody.append(createPageBreakParagraph(masterDocument));
    else if (sectionProperties) masterBody.append(masterDocument.importNode(sectionProperties, true));
  }
  let serialized = new XMLSerializer().serializeToString(masterDocument);
  serialized = serialized.replace(/^\uFEFF/, "").replace(/^<\?xml[^>]*\?>\s*/i, "");
  serialized = `${XML_DECLARATION}\n${serialized}`;
  masterZip.file("word/document.xml", serialized);
  return masterZip.generateAsync({
    compression: "DEFLATE", compressionOptions: { level: 6 },
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    type: "blob",
  });
}

// ─── Preview yordamchi funksiyalar ────────────────────────────────────────────

function syncPreviewScale(previewViewport) {
  const wrapper = previewViewport.querySelector(".docx-wrapper");
  const page = previewViewport.querySelector("section.docx");
  if (!(wrapper instanceof HTMLElement) || !(page instanceof HTMLElement)) {
    previewViewport.classList.remove("is-scaled"); return;
  }
  wrapper.style.transform = ""; wrapper.style.width = ""; wrapper.style.height = "";
  wrapper.style.margin = ""; wrapper.style.maxWidth = "";
  page.style.transform = ""; page.style.transformOrigin = "";
  const previewStyles = window.getComputedStyle(previewViewport);
  const horizontalPadding =
    Number.parseFloat(previewStyles.paddingLeft || "0") +
    Number.parseFloat(previewStyles.paddingRight || "0");
  const naturalWidth = Math.ceil(Math.max(page.scrollWidth, page.getBoundingClientRect().width));
  const naturalHeight = Math.ceil(Math.max(page.scrollHeight, page.getBoundingClientRect().height));
  const availableWidth = Math.max(previewViewport.clientWidth - horizontalPadding - 2, 120);
  const scale = naturalWidth > availableWidth ? availableWidth / naturalWidth : 1;
  if (scale < 0.999) {
    const scaledWidth = naturalWidth * scale;
    wrapper.style.width = `${Math.ceil(scaledWidth)}px`;
    wrapper.style.height = `${Math.ceil(naturalHeight * scale)}px`;
    wrapper.style.margin = "0 auto";
    wrapper.style.maxWidth = `${Math.ceil(scaledWidth)}px`;
    page.style.transformOrigin = "top left";
    page.style.transform = `scale(${scale})`;
    previewViewport.classList.add("is-scaled");
  } else {
    previewViewport.classList.remove("is-scaled");
  }
}

function normalizeText(value) {
  return String(value || "").toLowerCase().replace(/[''`]/g, "'").replace(/\s+/g, " ").trim();
}

function findBestTextElement(root, matcher) {
  const elements = Array.from(root.querySelectorAll("*")).filter((el) => {
    const text = normalizeText(el.textContent);
    return text && matcher(text);
  });
  if (!elements.length) return null;
  return elements.sort((l, r) => normalizeText(l.textContent).length - normalizeText(r.textContent).length)[0];
}

function syncFooterLine(previewViewport) {
  const wrapper = previewViewport.querySelector(".docx-wrapper");
  const page = previewViewport.querySelector("section.docx");
  if (!(wrapper instanceof HTMLElement) || !(page instanceof HTMLElement)) return;
  wrapper.querySelectorAll(".preview-footer-line").forEach((line) => line.remove());
  const leftMarker = findBestTextElement(wrapper, (t) => t.includes("bo'lim boshlig'i") || t.includes("bo'lim boshligi"));
  const rightMarker = findBestTextElement(wrapper, (t) => t.includes("u.rasulov"));
  if (!(leftMarker instanceof HTMLElement) || !(rightMarker instanceof HTMLElement)) return;
  const wrapperRect = wrapper.getBoundingClientRect();
  const pageRect = page.getBoundingClientRect();
  const leftRect = leftMarker.getBoundingClientRect();
  const rightRect = rightMarker.getBoundingClientRect();
  const lineLeft = Math.max(pageRect.left - wrapperRect.left + 28, 14);
  const lineRight = Math.min(pageRect.right - wrapperRect.left - 28, wrapper.clientWidth - 14);
  const lineTop = Math.max(Math.max(leftRect.bottom, rightRect.bottom) - wrapperRect.top + 18, 12);
  if (lineRight <= lineLeft) return;
  const line = document.createElement("div");
  line.className = "preview-footer-line";
  line.style.left = `${lineLeft}px`;
  line.style.top = `${lineTop}px`;
  line.style.width = `${lineRight - lineLeft}px`;
  wrapper.append(line);
}

// ─── TemplateSection ──────────────────────────────────────────────────────────

function TemplateSection({ globalsReady, onAddPreparedItem }) {
  const [formValues, setFormValues] = useState(EMPTY_FORM);
  const [status, setStatus] = useState("Kutubxonalar yuklanmoqda...");
  const [statusError, setStatusError] = useState(false);
  const [downloadUrl, setDownloadUrl] = useState("");
  const [downloadName, setDownloadName] = useState(`${TEMPLATE_CONFIG.downloadPrefix}-tayyor.docx`);
  const [latestGeneratedBlob, setLatestGeneratedBlob] = useState(null);
  const [templateBuffer, setTemplateBuffer] = useState(null);
  const previewRef = useRef(null);
  const dateInputRef = useRef(null);
  const flatpickrRef = useRef(null);
  const renderTimerRef = useRef(null);

  const isLoading = !statusError && (
    status.includes("yuklanmoqda") || status.includes("yangilanmoqda")
  );
  const isReady = !statusError && !isLoading && !!latestGeneratedBlob;

  useEffect(() => {
    if (!globalsReady) { setStatus("Kutubxonalar yuklanmoqda..."); setStatusError(false); return; }
    setStatus("Shablon yuklanmoqda..."); setStatusError(false);
  }, [globalsReady]);

  useEffect(() => {
    let cancelled = false;
    if (!globalsReady) return undefined;
    fetch(TEMPLATE_CONFIG.templatePath)
      .then((res) => { if (!res.ok) throw new Error(`${TEMPLATE_CONFIG.templatePath} yuklanmadi`); return res.arrayBuffer(); })
      .then((buffer) => { if (!cancelled) setTemplateBuffer(buffer); })
      .catch((error) => { if (!cancelled) { setStatus(error.message); setStatusError(true); } });
    return () => { cancelled = true; };
  }, [globalsReady]);

  useEffect(() => {
    if (!globalsReady || !dateInputRef.current || typeof window.flatpickr !== "function") return undefined;
    const instance = window.flatpickr(dateInputRef.current, {
      allowInput: true, clickOpens: true, dateFormat: "d.m.Y", disableMobile: true,
      locale: { firstDayOfWeek: 1 },
      onChange: (_, dateStr) => { setFormValues((c) => ({ ...c, requestDate: formatDateDigits(dateStr) })); },
      onValueUpdate: (_, dateStr) => {
        setFormValues((c) => {
          const next = formatDateDigits(dateStr);
          return c.requestDate === next ? c : { ...c, requestDate: next };
        });
      },
    });
    flatpickrRef.current = instance;
    return () => { instance.destroy(); flatpickrRef.current = null; };
  }, [globalsReady]);

  useEffect(() => {
    function handleResize() {
      if (previewRef.current) { syncPreviewScale(previewRef.current); syncFooterLine(previewRef.current); }
    }
    const observer = typeof window.ResizeObserver === "function"
      ? new window.ResizeObserver(() => { if (previewRef.current) { syncPreviewScale(previewRef.current); syncFooterLine(previewRef.current); } })
      : null;
    if (observer && previewRef.current) observer.observe(previewRef.current);
    window.addEventListener("resize", handleResize);
    return () => { window.removeEventListener("resize", handleResize); observer?.disconnect(); };
  }, []);

  useEffect(() => {
    if (!templateBuffer || !globalsReady || !previewRef.current) return undefined;
    window.clearTimeout(renderTimerRef.current);
    renderTimerRef.current = window.setTimeout(async () => {
      try {
        setStatus("Word yangilanmoqda..."); setStatusError(false);
        const blob = await buildDocxBlob(templateBuffer, formValues);
        if (previewRef.current) {
          previewRef.current.innerHTML = "";
          await window.docx.renderAsync(blob, previewRef.current, previewRef.current, {
            breakPages: true, experimental: false, ignoreHeight: false, ignoreWidth: false, inWrapper: true,
          });
          syncPreviewScale(previewRef.current); syncFooterLine(previewRef.current);
          window.requestAnimationFrame(() => { if (previewRef.current) { syncPreviewScale(previewRef.current); syncFooterLine(previewRef.current); } });
          window.setTimeout(() => { if (previewRef.current) { syncPreviewScale(previewRef.current); syncFooterLine(previewRef.current); } }, 120);
        }
        setDownloadUrl((c) => { if (c) URL.revokeObjectURL(c); return URL.createObjectURL(blob); });
        setLatestGeneratedBlob(blob);
        setDownloadName(buildDownloadName(formValues.applicantName, TEMPLATE_CONFIG.downloadPrefix));
        setStatus("Tayyor. Preview va download yangilandi.");
      } catch (error) {
        setLatestGeneratedBlob(null); setStatus(error.message || "Word yangilanmadi"); setStatusError(true);
      }
    }, 180);
    return () => window.clearTimeout(renderTimerRef.current);
  }, [formValues, globalsReady, templateBuffer]);

  useEffect(() => { return () => { if (downloadUrl) URL.revokeObjectURL(downloadUrl); }; }, [downloadUrl]);

  function handleAddCurrentDocument() {
    if (!latestGeneratedBlob) { setStatus("Avval hujjat to'liq tayyor bo'lsin"); setStatusError(true); return; }
    onAddPreparedItem({
      blob: latestGeneratedBlob,
      fileName: buildDownloadName(formValues.applicantName, TEMPLATE_CONFIG.downloadPrefix),
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      templateId: TEMPLATE_CONFIG.id,
      title: TEMPLATE_CONFIG.title,
      sectionLabel: TEMPLATE_CONFIG.sectionLabel,
      summary: [
        formValues.applicantName || TEMPLATE_CONFIG.placeholders.applicantName,
        `${formValues.requestNumber || TEMPLATE_CONFIG.placeholders.requestNumber}/${TEMPLATE_CONFIG.requestNumberSuffix}`,
      ].join(" · "),
    });
    setStatus("Hujjat umumiy ro'yxatga qo'shildi."); setStatusError(false);
  }

  function handleInputChange(event) {
    const { name, value } = event.target;
    setFormValues((c) => ({ ...c, [name]: name === "requestDate" ? formatDateDigits(value) : value }));
  }

  return (
    <div className="grid gap-5">

      {/* ── Forma kartasi ── */}
      <Card className="overflow-hidden border-0 shadow-[0_20px_60px_rgba(66,52,24,0.13)]">
        {/* Yashil header band */}
        <div className="bg-gradient-to-br from-[#0d6b57] via-[#0a5c4a] to-[#084738] p-5">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 flex-shrink-0 items-center justify-center rounded-xl bg-white/15 shadow-inner">
              <FileText className="h-5 w-5 text-white" />
            </div>
            <div>
              <p className="text-[10px] font-bold uppercase tracking-[0.12em] text-emerald-200/80">
                Ma&apos;lumotlar kiriting
              </p>
              <h3 className="text-base font-bold leading-tight text-white">
                Hujjatni to&apos;ldirish
              </h3>
            </div>
          </div>

          {/* Template info chips */}
          <div className="mt-4 flex flex-wrap gap-2">
            <span className="inline-flex items-center gap-1 rounded-full bg-white/12 px-2.5 py-1 text-[11px] font-semibold text-emerald-100">
              <MapPin className="h-3 w-3" /> Asaka tuman
            </span>
            <span className="inline-flex items-center gap-1 rounded-full bg-white/12 px-2.5 py-1 text-[11px] font-semibold text-emerald-100">
              <FileText className="h-3 w-3" /> Hududgaz javobi
            </span>
          </div>
        </div>

        {/* Maydonlar */}
        <CardContent className="grid gap-4 p-5">
          {/* Inputlar — responsive grid */}
          <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4">
            {FIELD_DEFINITIONS.map((field) => {
              const Icon = field.icon;
              return (
                <div key={field.name} className="grid gap-1.5">
                  <Label
                    htmlFor={`field-${field.name}`}
                    className="flex items-center gap-1.5 text-[13px] font-semibold text-[#1f2521]"
                  >
                    <Icon className="h-3.5 w-3.5 text-[#0d6b57]" />
                    {field.label}
                  </Label>

                  {field.name === "requestNumber" ? (
                    <div className="flex items-center gap-2">
                      <Input
                        id={`field-${field.name}`}
                        name={field.name}
                        type={field.type}
                        placeholder={TEMPLATE_CONFIG.placeholders[field.name]}
                        value={formValues[field.name]}
                        onChange={handleInputChange}
                        className="flex-1 h-10"
                      />
                      <div className="flex h-10 flex-shrink-0 items-center rounded-lg border border-[rgba(13,107,87,0.3)] bg-[rgba(13,107,87,0.07)] px-3">
                        <span className="text-sm font-bold text-[#0d6b57]">/26</span>
                      </div>
                    </div>
                  ) : (
                    <Input
                      ref={field.name === "requestDate" ? dateInputRef : undefined}
                      id={`field-${field.name}`}
                      name={field.name}
                      type={field.type}
                      inputMode={field.inputMode}
                      placeholder={TEMPLATE_CONFIG.placeholders[field.name]}
                      value={formValues[field.name]}
                      onChange={handleInputChange}
                      className="h-10"
                    />
                  )}

                  {field.hint ? (
                    <p className="text-[11px] text-[#60655f]">{field.hint}</p>
                  ) : null}
                </div>
              );
            })}
          </div>

          <Separator className="my-1" />

          {/* Status qatori */}
          <div className="flex items-start gap-2 rounded-lg bg-[rgba(31,37,33,0.04)] p-3">
            {statusError ? (
              <AlertCircle className="mt-0.5 h-4 w-4 flex-shrink-0 text-red-500" />
            ) : isLoading ? (
              <Loader2 className="mt-0.5 h-4 w-4 flex-shrink-0 animate-spin text-[#0d6b57]" />
            ) : (
              <CheckCircle2 className="mt-0.5 h-4 w-4 flex-shrink-0 text-[#0d6b57]" />
            )}
            <p className={`text-[13px] leading-snug ${statusError ? "font-semibold text-red-600" : "text-[#60655f]"}`}>
              {status}
            </p>
          </div>

          {/* Harakat tugmalari */}
          <div className="flex flex-col gap-2.5 sm:flex-row">
            <Button
              variant="secondary"
              disabled={!latestGeneratedBlob}
              onClick={handleAddCurrentDocument}
              type="button"
              className="h-10 flex-1 gap-1.5 text-sm"
            >
              <Layers className="h-4 w-4" />
              Ro&apos;yxatga qo&apos;shish
            </Button>

            <a
              aria-disabled={downloadUrl ? "false" : "true"}
              className={`glow-button flex-1${downloadUrl ? "" : " glow-button-disabled"}`}
              download={downloadName}
              href={downloadUrl || "#"}
            >
              <span aria-hidden="true" className="glow-button-orbit" />
              <span aria-hidden="true" className="glow-button-shine" />
              <span className="glow-button-inner !py-[10px] !px-4 gap-2">
                <Download className="h-4 w-4 flex-shrink-0" />
                <span className="glow-button-label text-sm">Download Word</span>
              </span>
            </a>
          </div>
        </CardContent>
      </Card>

      {/* ── Preview kartasi ── */}
      <Card className="overflow-hidden border-0 shadow-[0_20px_60px_rgba(66,52,24,0.13)]">
        {/* Preview header */}
        <div className="flex items-center justify-between border-b border-[rgba(31,37,33,0.08)] px-5 py-4">
          <div className="flex items-center gap-2.5">
            <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[rgba(13,107,87,0.1)]">
              <Eye className="h-4 w-4 text-[#0d6b57]" />
            </div>
            <div>
              <h3 className="text-[15px] font-bold text-[#1f2521]">Jonli ko&apos;rinish</h3>
              <p className="text-[11px] text-[#60655f]">Avtomatik yangilanadi</p>
            </div>
          </div>

          {/* LIVE badge */}
          <div className="flex items-center gap-1.5 rounded-full border border-red-200 bg-red-50 px-2.5 py-1">
            <div className="h-1.5 w-1.5 animate-pulse rounded-full bg-red-500" />
            <span className="text-[11px] font-bold tracking-wider text-red-600">LIVE</span>
          </div>
        </div>

        <CardContent className="p-4">
          <div className="preview-viewport" ref={previewRef}>
            <div className="preview-placeholder">Preview shu yerda ko&apos;rinadi.</div>
          </div>
        </CardContent>
      </Card>
    </div>
  );
}

// ─── BundlePanel ──────────────────────────────────────────────────────────────

function BundlePanel({ bundleError, bundleFileName, bundleStatus, combinedDownloadUrl, preparedItems, onClear, onRemove }) {
  const isMerging = !bundleError && bundleStatus.includes("tayyorlanmoqda");

  return (
    <Card className="overflow-hidden border-0 shadow-[0_20px_60px_rgba(66,52,24,0.13)]">

      {/* Panel header */}
      <div className="flex items-center justify-between border-b border-[rgba(31,37,33,0.08)] px-5 py-4">
        <div className="flex items-center gap-2.5">
          <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-[rgba(13,107,87,0.1)]">
            <Layers className="h-4 w-4 text-[#0d6b57]" />
          </div>
          <div>
            <h3 className="text-[15px] font-bold text-[#1f2521]">Yig&apos;ilgan hujjatlar</h3>
            <p className="text-[11px] text-[#60655f]">
              Tayyor bo&apos;lgandan so&apos;ng bitta Word faylga jamlanadi
            </p>
          </div>
        </div>
        <Badge variant={preparedItems.length ? "default" : "secondary"} className="text-sm px-3 py-1">
          {preparedItems.length} ta
        </Badge>
      </div>

      <CardContent className="grid gap-4 p-5">
        {/* Hujjatlar ro'yxati */}
        {preparedItems.length ? (
          <div className={`grid gap-2${preparedItems.length > 4 ? " bundle-list-scroll" : ""}`}>
            {preparedItems.map((item, index) => (
              <div
                key={item.id}
                className="flex items-center gap-3 rounded-xl border border-[rgba(31,37,33,0.08)] bg-white/80 p-3 shadow-sm transition-shadow hover:shadow-md"
              >
                {/* Raqam */}
                <div className="flex h-9 w-9 flex-shrink-0 items-center justify-center rounded-lg bg-gradient-to-br from-[#0d6b57] to-[#084738] text-xs font-bold text-white shadow-sm">
                  {String(index + 1).padStart(2, "0")}
                </div>

                {/* Ma'lumot */}
                <div className="min-w-0 flex-1 grid gap-0.5">
                  <span className="truncate text-sm font-semibold text-[#1f2521]">
                    {item.title}
                  </span>
                  <span className="truncate text-xs text-[#60655f]">{item.summary}</span>
                </div>

                {/* O'chirish */}
                <button
                  className="flex h-8 w-8 flex-shrink-0 items-center justify-center rounded-lg text-[#60655f] transition-all hover:bg-red-50 hover:text-red-500"
                  onClick={() => onRemove(item.id)}
                  type="button"
                  aria-label="O'chirish"
                >
                  <X className="h-4 w-4" />
                </button>
              </div>
            ))}
          </div>
        ) : (
          <div className="flex flex-col items-center gap-2 rounded-xl border border-dashed border-[rgba(13,107,87,0.2)] bg-[rgba(13,107,87,0.03)] py-8 text-center">
            <div className="flex h-10 w-10 items-center justify-center rounded-full bg-[rgba(13,107,87,0.08)]">
              <Layers className="h-5 w-5 text-[#0d6b57]/60" />
            </div>
            <p className="text-sm text-[#60655f]">
              Avval hujjat tayyorlab <strong className="text-[#0d6b57]">Ro&apos;yxatga qo&apos;shish</strong> tugmasini bosing.
            </p>
          </div>
        )}

        <Separator />

        {/* Status va tugmalar */}
        <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-2">
            {bundleError ? (
              <AlertCircle className="h-4 w-4 flex-shrink-0 text-red-500" />
            ) : isMerging ? (
              <Loader2 className="h-4 w-4 flex-shrink-0 animate-spin text-[#0d6b57]" />
            ) : combinedDownloadUrl ? (
              <CheckCircle2 className="h-4 w-4 flex-shrink-0 text-[#0d6b57]" />
            ) : (
              <div className="h-4 w-4 flex-shrink-0" />
            )}
            <p className={`text-[13px] ${bundleError ? "font-semibold text-red-600" : "text-[#60655f]"}`}>
              {bundleError || bundleStatus}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2.5">
            <Button
              variant="secondary"
              disabled={!preparedItems.length}
              onClick={onClear}
              type="button"
              className="h-9 text-sm gap-1.5"
            >
              <X className="h-3.5 w-3.5" />
              Tozalash
            </Button>
            <a
              aria-disabled={combinedDownloadUrl ? "false" : "true"}
              className={`glow-button${combinedDownloadUrl ? "" : " glow-button-disabled"}`}
              download={bundleFileName}
              href={combinedDownloadUrl || "#"}
            >
              <span aria-hidden="true" className="glow-button-orbit" />
              <span aria-hidden="true" className="glow-button-shine" />
              <span className="glow-button-inner !py-[10px] !px-4 gap-2">
                <Download className="h-4 w-4 flex-shrink-0" />
                <span className="glow-button-label text-sm">Bitta Word Yuklash</span>
              </span>
            </a>
          </div>
        </div>
      </CardContent>
    </Card>
  );
}

// ─── App ──────────────────────────────────────────────────────────────────────

function clearLegacyDailyLimitState() {
  if (typeof window === "undefined") return;
  window.localStorage.removeItem(LEGACY_DAILY_LIMIT_STORAGE_KEY);
}

function App() {
  const [bundleError, setBundleError] = useState("");
  const [bundleFileName, setBundleFileName] = useState("xujjatlar-jamlanma.docx");
  const [bundleStatus, setBundleStatus] = useState("Ro'yxat bo'sh.");
  const [combinedDownloadUrl, setCombinedDownloadUrl] = useState("");
  const [globalsReady, setGlobalsReady] = useState(false);
  const [preparedItems, setPreparedItems] = useState([]);
  const [preparedItemsHydrated, setPreparedItemsHydrated] = useState(false);
  const [typingText, setTypingText] = useState("");
  const [globalError, setGlobalError] = useState("");

  useEffect(() => {
    let cancelled = false;
    waitForGlobals(["JSZip", "docx", "flatpickr"])
      .then(() => { if (!cancelled) { setGlobalsReady(true); setGlobalError(""); } })
      .catch((error) => { if (!cancelled) setGlobalError(error.message); });
    return () => { cancelled = true; };
  }, []);

  useEffect(() => { clearLegacyDailyLimitState(); }, []);

  useEffect(() => {
    let cancelled = false;
    async function hydratePreparedItems() {
      try {
        const restoredItems = await hydratePreparedItemsFromStorage();
        if (!cancelled) { setPreparedItems(restoredItems); setPreparedItemsHydrated(true); }
      } catch (_) {
        if (!cancelled) {
          window.localStorage.removeItem(PREPARED_ITEMS_STORAGE_KEY);
          setPreparedItemsHydrated(true);
          setBundleError("Saqlangan ro'yxatni tiklab bo'lmadi, qaytadan qo'shing.");
        }
      }
    }
    hydratePreparedItems();
    return () => { cancelled = true; };
  }, []);

  useEffect(() => {
    let cancelled = false;
    if (!preparedItemsHydrated) return undefined;
    async function persist() {
      try { await persistPreparedItemsToStorage(preparedItems); }
      catch (_) { if (!cancelled) setBundleError("Ro'yxatni saqlab bo'lmadi."); }
    }
    persist();
    return () => { cancelled = true; };
  }, [preparedItems, preparedItemsHydrated]);

  useEffect(() => {
    let cancelled = false;
    if (!preparedItems.length) {
      setBundleError(""); setBundleStatus("Ro'yxat bo'sh."); setBundleFileName("xujjatlar-jamlanma.docx");
      setCombinedDownloadUrl((c) => { if (c) URL.revokeObjectURL(c); return ""; });
      return undefined;
    }
    setBundleError(""); setBundleStatus("Bitta Word fayl tayyorlanmoqda...");
    mergePreparedDocuments(preparedItems)
      .then((blob) => {
        if (cancelled) return;
        setCombinedDownloadUrl((c) => { if (c) URL.revokeObjectURL(c); return URL.createObjectURL(blob); });
        setBundleFileName(`jamlanma-${preparedItems.length}-ta-hujjat.docx`);
        setBundleStatus(`${preparedItems.length} ta hujjat bitta Word faylga jamlandi.`);
      })
      .catch((error) => { if (!cancelled) setBundleError(error.message || "Umumiy Word tayyor bo'lmadi"); });
    return () => { cancelled = true; };
  }, [preparedItems]);

  useEffect(() => {
    return () => { if (combinedDownloadUrl) URL.revokeObjectURL(combinedDownloadUrl); };
  }, [combinedDownloadUrl]);

  useEffect(() => {
    let cancelled = false; let deleting = false; let index = 0;
    const phrase = "Developers: Ikromov Solijon va Adhamjonov Doston";
    let timeoutId;
    function tick() {
      if (cancelled) return;
      setTypingText(phrase.slice(0, index));
      let delay = deleting ? 65 : 110;
      if (!deleting && index < phrase.length) { index += 1; }
      else if (!deleting && index === phrase.length) { deleting = true; delay = 1400; }
      else if (deleting && index > 0) { index -= 1; delay = 42; }
      else { deleting = false; delay = 320; }
      timeoutId = window.setTimeout(tick, delay);
    }
    tick();
    return () => { cancelled = true; window.clearTimeout(timeoutId); };
  }, []);

  function handleAddPreparedItem(item) { setPreparedItems((c) => [...c, item]); return true; }
  function handleRemovePreparedItem(itemId) { setPreparedItems((c) => c.filter((i) => i.id !== itemId)); }
  function handleClearPreparedItems() { setPreparedItems([]); }

  return (
    <div className="app-shell">
      <div
        aria-hidden="false"
        className="app-content"
      >
        <main className="page">

          {/* ── Hero ── */}
          <section className="hero">
            <p className="typing-line">
              <span>{typingText}</span>
              <span aria-hidden="true" className="typing-caret" />
            </p>
            <h1>Xujjatlarni tayyorlash</h1>
            <p className="subtitle">
              Ma&apos;lumotlarni kiriting — Word hujjati real vaqtda yangilanib,
              yuklab olishga tayyor bo&apos;ladi.
            </p>

            {/* Template ko'rsatkich */}
            <div className="mt-5 inline-flex items-center gap-2 rounded-full border border-[rgba(13,107,87,0.22)] bg-[rgba(13,107,87,0.07)] px-4 py-1.5">
              <MapPin className="h-3.5 w-3.5 text-[#0d6b57]" />
              <span className="text-sm font-semibold text-[#0d6b57]">
                Asaka tuman · Hududgaz javobi
              </span>
            </div>

            {globalError ? (
              <div className="mt-4 flex items-center gap-2 rounded-xl border border-red-200 bg-red-50 px-4 py-2.5 mx-auto w-fit">
                <AlertCircle className="h-4 w-4 text-red-500" />
                <p className="text-sm font-semibold text-red-600">{globalError}</p>
              </div>
            ) : null}
          </section>

          {/* ── Asosiy kontent ── */}
          <div className="section-stack">
            <TemplateSection
              globalsReady={globalsReady}
              onAddPreparedItem={handleAddPreparedItem}
            />
            <BundlePanel
              bundleError={bundleError}
              bundleFileName={bundleFileName}
              bundleStatus={bundleStatus}
              combinedDownloadUrl={combinedDownloadUrl}
              onClear={handleClearPreparedItems}
              onRemove={handleRemovePreparedItem}
              preparedItems={preparedItems}
            />
          </div>
        </main>
      </div>

    </div>
  );
}

export default App;
