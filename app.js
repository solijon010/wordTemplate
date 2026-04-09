const TEMPLATE_PATH = "./template.docx";
const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const DEFAULT_STATE = {
  applicantName: "",
  mfyName: "",
  streetName: "",
  houseNumber: "",
  requestNumber: "",
  requestDate: "",
};

const TEMPLATE_MATCHES = {
  applicantNames: ["Soliev Ikboljonga", "Soliev Ikboljon"],
  datePhrases: [
    "2026 yil 3 mart kungi",
    "2026 yil             3 mart kungi",
  ],
  mfyName: "Yuzlar",
  streetName: "Dexkonobod",
  houseNumber: "95",
  requestNumber: "\u2116215800-S2/26",
};

const monthNames = [
  "yanvar",
  "fevral",
  "mart",
  "aprel",
  "may",
  "iyun",
  "iyul",
  "avgust",
  "sentyabr",
  "oktyabr",
  "noyabr",
  "dekabr",
];

const form = document.getElementById("word-form");
const statusNode = document.getElementById("status");
const previewViewport = document.getElementById("previewViewport");
const downloadLink = document.getElementById("downloadLink");
const typingText = document.getElementById("typingText");

const state = {
  latestFileName: "hududgaz-tayyor.docx",
  latestObjectUrl: "",
  renderTimer: null,
  templateBuffer: null,
};

const typingState = {
  deleting: false,
  index: 0,
  phrase: "Developer Ikromov Solijon",
};

function setStatus(message, isError = false) {
  statusNode.textContent = message;
  statusNode.style.color = isError ? "#a13f2d" : "";
}

function getFormData() {
  const formData = new FormData(form);

  return {
    applicantName: String(formData.get("applicantName") || "").trim(),
    mfyName: String(formData.get("mfyName") || "").trim(),
    streetName: String(formData.get("streetName") || "").trim(),
    houseNumber: String(formData.get("houseNumber") || "").trim(),
    requestNumber: String(formData.get("requestNumber") || "").trim(),
    requestDate: String(formData.get("requestDate") || "").trim(),
  };
}

function formatDateDigits(value) {
  const digits = String(value || "").replace(/\D/g, "").slice(0, 8);
  const parts = [];

  if (digits.length > 0) {
    parts.push(digits.slice(0, 2));
  }
  if (digits.length > 2) {
    parts.push(digits.slice(2, 4));
  }
  if (digits.length > 4) {
    parts.push(digits.slice(4, 8));
  }

  return parts.join(".");
}

function parseRequestDate(rawValue) {
  const value = String(rawValue || "").trim();
  if (!value) {
    return null;
  }

  let year;
  let month;
  let day;

  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
    [year, month, day] = value.split("-").map(Number);
  } else {
    const normalized = value.replace(/[\/\-]/g, ".");
    const match = normalized.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);

    if (!match) {
      return null;
    }

    day = Number(match[1]);
    month = Number(match[2]);
    year = Number(match[3]);
  }

  const parsed = new Date(Date.UTC(year, month - 1, day));
  const isValid =
    parsed.getUTCFullYear() === year &&
    parsed.getUTCMonth() === month - 1 &&
    parsed.getUTCDate() === day;

  if (!isValid) {
    return null;
  }

  return { day, month, year };
}

function formatUzbekDate(rawValue, spacing = " ") {
  const parsed = parseRequestDate(rawValue);
  if (!parsed) {
    throw new Error("Sana formati noto'g'ri. Masalan: 15.03.2026");
  }

  return `${parsed.year} yil${spacing}${parsed.day} ${monthNames[parsed.month - 1]} kungi`;
}

function normalizeRequestNumber(value) {
  if (!value) {
    return TEMPLATE_MATCHES.requestNumber;
  }

  return value.startsWith("\u2116") ? value : `\u2116${value}`;
}

function getReplacementMap(formValues) {
  const hasCustomDate = Boolean(formValues.requestDate);

  return [
    ...TEMPLATE_MATCHES.applicantNames.map((value) => [
      value,
      formValues.applicantName || value,
    ]),
    ...TEMPLATE_MATCHES.datePhrases.map((value, index) => [
      value,
      hasCustomDate
        ? formatUzbekDate(
            formValues.requestDate,
            index === 0 ? " " : "             ",
          )
        : value,
    ]),
    [TEMPLATE_MATCHES.mfyName, formValues.mfyName || TEMPLATE_MATCHES.mfyName],
    [TEMPLATE_MATCHES.streetName, formValues.streetName || TEMPLATE_MATCHES.streetName],
    [TEMPLATE_MATCHES.houseNumber, formValues.houseNumber || TEMPLATE_MATCHES.houseNumber],
    [TEMPLATE_MATCHES.requestNumber, normalizeRequestNumber(formValues.requestNumber)],
  ];
}

function collectTextNodes(xmlDocument) {
  const nodes = Array.from(xmlDocument.getElementsByTagNameNS(WORD_NS, "t"));
  let cursor = 0;

  return nodes.map((node) => {
    const text = node.textContent || "";
    const entry = { node, text, start: cursor, end: cursor + text.length };
    cursor += text.length;
    return entry;
  });
}

function replaceTextAcrossRuns(xmlDocument, searchText, replacementText, forcedMatchIndex = null) {
  const textNodes = collectTextNodes(xmlDocument);
  const fullText = textNodes.map((entry) => entry.text).join("");
  const matchIndex = forcedMatchIndex === null ? fullText.indexOf(searchText) : forcedMatchIndex;

  if (matchIndex === -1) {
    return false;
  }

  const matchEnd = matchIndex + searchText.length;
  const affected = textNodes.filter(
    (entry) => entry.start < matchEnd && entry.end > matchIndex,
  );

  if (!affected.length) {
    throw new Error(`Text range topilmadi: ${searchText}`);
  }

  const first = affected[0];
  const last = affected[affected.length - 1];
  const prefix = first.text.slice(0, Math.max(0, matchIndex - first.start));
  const suffix = last.text.slice(Math.max(0, matchEnd - last.start));

  if (first === last) {
    first.node.textContent = `${prefix}${replacementText}${suffix}`;
    return true;
  }

  first.node.textContent = `${prefix}${replacementText}`;
  for (let index = 1; index < affected.length - 1; index += 1) {
    affected[index].node.textContent = "";
  }
  last.node.textContent = suffix;
  return true;
}

function replaceAllOccurrences(xmlDocument, searchText, replacementText) {
  if (searchText === replacementText) {
    return;
  }

  const textNodes = collectTextNodes(xmlDocument);
  const fullText = textNodes.map((entry) => entry.text).join("");
  const matchIndexes = [];
  let cursor = 0;

  while (cursor <= fullText.length) {
    const foundIndex = fullText.indexOf(searchText, cursor);
    if (foundIndex === -1) {
      break;
    }

    matchIndexes.push(foundIndex);
    cursor = foundIndex + searchText.length;
  }

  if (!matchIndexes.length) {
    throw new Error(`Template text topilmadi: ${searchText}`);
  }

  for (let index = matchIndexes.length - 1; index >= 0; index -= 1) {
    replaceTextAcrossRuns(xmlDocument, searchText, replacementText, matchIndexes[index]);
  }
}

function updateDocumentXml(xmlSource, replacementMap) {
  const parser = new DOMParser();
  const xmlDocument = parser.parseFromString(xmlSource, "application/xml");
  const parseError = xmlDocument.getElementsByTagName("parsererror")[0];

  if (parseError) {
    throw new Error("document.xml parse bo'lmadi");
  }

  for (const [searchText, replacementText] of replacementMap) {
    replaceAllOccurrences(xmlDocument, searchText, replacementText);
  }

  let serialized = new XMLSerializer().serializeToString(xmlDocument);
  serialized = serialized.replace(/^\uFEFF/, "").replace(/^<\?xml[^>]*\?>\s*/i, "");

  if (/^\uFEFF?\s*<\?xml/i.test(xmlSource)) {
    serialized = `${XML_DECLARATION}\n${serialized}`;
  }

  return serialized;
}

async function buildDocxBlob(formValues) {
  const workingBuffer = state.templateBuffer.slice(0);
  const zip = await window.JSZip.loadAsync(workingBuffer);
  const documentXml = await zip.file("word/document.xml").async("string");
  const nextDocumentXml = updateDocumentXml(documentXml, getReplacementMap(formValues));

  zip.file("word/document.xml", nextDocumentXml);

  return zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

function updateDownloadLink(blob, formValues) {
  if (state.latestObjectUrl) {
    URL.revokeObjectURL(state.latestObjectUrl);
  }

  state.latestObjectUrl = URL.createObjectURL(blob);
  state.latestFileName = `${(formValues.applicantName || "hududgaz")
    .toLowerCase()
    .replace(/[^a-z0-9]+/gi, "-")
    .replace(/^-+|-+$/g, "") || "hududgaz"}-tayyor.docx`;

  downloadLink.href = state.latestObjectUrl;
  downloadLink.download = state.latestFileName;
  downloadLink.classList.remove("disabled");
  downloadLink.setAttribute("aria-disabled", "false");
}

async function renderPreview(blob) {
  previewViewport.innerHTML = "";
  await window.docx.renderAsync(blob, previewViewport, previewViewport, {
    breakPages: true,
    experimental: false,
    ignoreHeight: false,
    ignoreWidth: false,
    inWrapper: true,
  });
  syncPreviewScale();
  window.requestAnimationFrame(() => {
    syncPreviewScale();
  });
}

async function rebuildDocument() {
  if (!state.templateBuffer) {
    return;
  }

  const formValues = getFormData();
  setStatus("Word yangilanmoqda...");

  try {
    const blob = await buildDocxBlob(formValues);
    await renderPreview(blob);
    updateDownloadLink(blob, formValues);
    setStatus("Tayyor. Preview va download yangilandi.");
  } catch (error) {
    console.error(error);
    setStatus(error.message || "Word yangilanmadi", true);
  }
}

function scheduleRebuild() {
  window.clearTimeout(state.renderTimer);
  state.renderTimer = window.setTimeout(rebuildDocument, 180);
}

function syncPreviewScale() {
  const wrapper = previewViewport.querySelector(".docx-wrapper");
  const page = previewViewport.querySelector("section.docx");

  if (!(wrapper instanceof HTMLElement) || !(page instanceof HTMLElement)) {
    previewViewport.classList.remove("is-scaled");
    return;
  }

  wrapper.style.transform = "";
  wrapper.style.width = "";
  wrapper.style.height = "";
  wrapper.style.margin = "";

  const naturalWidth = page.offsetWidth;
  const naturalHeight = wrapper.scrollHeight;
  const availableWidth = Math.max(previewViewport.clientWidth - 8, 120);
  const scale = naturalWidth > availableWidth ? availableWidth / naturalWidth : 1;

  if (scale < 0.999) {
    const scaledWidth = naturalWidth * scale;
    const offsetX = Math.max((availableWidth - scaledWidth) / 2, 0);

    wrapper.style.width = `${naturalWidth}px`;
    wrapper.style.height = `${naturalHeight * scale}px`;
    wrapper.style.margin = "0";
    wrapper.style.transformOrigin = "top left";
    wrapper.style.transform = `translateX(${offsetX}px) scale(${scale})`;
    previewViewport.classList.add("is-scaled");
  } else {
    wrapper.style.transformOrigin = "";
    previewViewport.classList.remove("is-scaled");
  }
}

function initDatePicker() {
  const dateInput = form.elements.namedItem("requestDate");
  if (!(dateInput instanceof HTMLInputElement) || typeof window.flatpickr !== "function") {
    return;
  }

  window.flatpickr(dateInput, {
    allowInput: true,
    clickOpens: true,
    dateFormat: "d.m.Y",
    disableMobile: true,
    locale: {
      firstDayOfWeek: 1,
    },
    onChange: () => {
      dateInput.value = formatDateDigits(dateInput.value);
      scheduleRebuild();
    },
    onValueUpdate: () => {
      dateInput.value = formatDateDigits(dateInput.value);
    },
  });
}

function handleFormInput(event) {
  if (event.target instanceof HTMLInputElement && event.target.name === "requestDate") {
    const digitsBeforeCaret = event.target.value
      .slice(0, event.target.selectionStart || 0)
      .replace(/\D/g, "").length;

    event.target.value = formatDateDigits(event.target.value);

    let seenDigits = 0;
    let caretIndex = event.target.value.length;
    for (let index = 0; index < event.target.value.length; index += 1) {
      if (/\d/.test(event.target.value[index])) {
        seenDigits += 1;
      }

      if (seenDigits >= digitsBeforeCaret) {
        caretIndex = index + 1;
        break;
      }
    }

    event.target.setSelectionRange(caretIndex, caretIndex);
  }

  scheduleRebuild();
}

function startTypingEffect() {
  if (!typingText) {
    return;
  }

  const { phrase } = typingState;
  typingText.textContent = phrase.slice(0, typingState.index);

  let delay = typingState.deleting ? 70 : 115;

  if (!typingState.deleting && typingState.index < phrase.length) {
    typingState.index += 1;
  } else if (!typingState.deleting && typingState.index === phrase.length) {
    typingState.deleting = true;
    delay = 1400;
  } else if (typingState.deleting && typingState.index > 0) {
    typingState.index -= 1;
    delay = 45;
  } else {
    typingState.deleting = false;
    delay = 380;
  }

  window.setTimeout(startTypingEffect, delay);
}

async function loadTemplate() {
  if (!window.JSZip || !window.docx) {
    throw new Error("Kerakli kutubxonalar yuklanmadi");
  }

  const response = await fetch(TEMPLATE_PATH);
  if (!response.ok) {
    throw new Error("template.docx yuklanmadi");
  }

  state.templateBuffer = await response.arrayBuffer();
}

async function init() {
  try {
    Object.entries(DEFAULT_STATE).forEach(([key, value]) => {
      const input = form.elements.namedItem(key);
      if (input) {
        input.value = value;
      }
    });

    initDatePicker();
    startTypingEffect();
    await loadTemplate();
    form.addEventListener("input", handleFormInput);
    form.addEventListener("change", scheduleRebuild);
    window.addEventListener("resize", syncPreviewScale);
    await rebuildDocument();
  } catch (error) {
    console.error(error);
    setStatus(error.message || "Ilova ishga tushmadi", true);
  }
}

window.addEventListener("beforeunload", () => {
  if (state.latestObjectUrl) {
    URL.revokeObjectURL(state.latestObjectUrl);
  }
});

window.addEventListener("DOMContentLoaded", init);
