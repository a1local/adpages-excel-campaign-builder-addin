const LIMITS = {
  headline: 30,
  description: 90
};

const initialValues = {
  baseUrl: "https://example.com/landing-page",
  source: "google",
  medium: "cpc",
  campaign: "local-service-audit",
  term: "",
  content: ""
};

const fields = {};

function getElement(id) {
  const element = document.getElementById(id);
  if (!element) {
    throw new Error(`Missing element: ${id}`);
  }
  return element;
}

function normalizeUtmValue(value) {
  return value
    .trim()
    .replace(/\s+/g, "-")
    .replace(/[^a-zA-Z0-9._~-]/g, "-")
    .replace(/-+/g, "-")
    .replace(/^-|-$/g, "")
    .toLowerCase();
}

function buildUtmUrl(input) {
  const base = input.baseUrl.trim();
  if (!base) {
    throw new Error("Base URL is required.");
  }

  const url = new URL(base);
  if (!["http:", "https:"].includes(url.protocol)) {
    throw new Error("Base URL must use http or https.");
  }

  const params = {
    utm_source: input.source,
    utm_medium: input.medium,
    utm_campaign: input.campaign,
    utm_term: input.term,
    utm_content: input.content
  };

  for (const [key, rawValue] of Object.entries(params)) {
    const value = normalizeUtmValue(rawValue);
    if (value) {
      url.searchParams.set(key, value);
    } else {
      url.searchParams.delete(key);
    }
  }

  return url.toString();
}

function readUtmInput() {
  return {
    baseUrl: fields.baseUrl.value,
    source: fields.source.value,
    medium: fields.medium.value,
    campaign: fields.campaign.value,
    term: fields.term.value,
    content: fields.content.value
  };
}

function setStatus(element, message, isError = false) {
  element.textContent = message;
  element.classList.toggle("message-error", isError);
}

function generateUrl() {
  try {
    const url = buildUtmUrl(readUtmInput());
    fields.result.value = url;
    setStatus(fields.utmStatus, "URL ready.");
  } catch (error) {
    fields.result.value = "";
    setStatus(fields.utmStatus, error.message, true);
  }
}

async function copyGeneratedUrl() {
  if (!fields.result.value) {
    generateUrl();
  }

  if (!fields.result.value) {
    return;
  }

  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(fields.result.value);
    } else {
      fields.result.focus();
      fields.result.select();
      document.execCommand("copy");
    }
    setStatus(fields.utmStatus, "Copied.");
  } catch (error) {
    setStatus(fields.utmStatus, "Copy failed. Select the result manually.", true);
  }
}

function resetUrlFields() {
  fields.baseUrl.value = initialValues.baseUrl;
  fields.source.value = initialValues.source;
  fields.medium.value = initialValues.medium;
  fields.campaign.value = initialValues.campaign;
  fields.term.value = initialValues.term;
  fields.content.value = initialValues.content;
  fields.result.value = "";
  setStatus(fields.utmStatus, "");
}

function splitCopyLines(value) {
  return value
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
}

function countCharacters(value) {
  return Array.from(value).length;
}

function scoreCopyLine(value, limit) {
  const count = countCharacters(value);
  if (count > limit) {
    return { count, state: "over", label: `${count}/${limit}` };
  }
  if (count >= limit - 3) {
    return { count, state: "warn", label: `${count}/${limit}` };
  }
  return { count, state: "ok", label: `${count}/${limit}` };
}

function renderCopyGroup(title, values, limit) {
  const fragment = document.createDocumentFragment();

  if (values.length === 0) {
    const empty = document.createElement("div");
    empty.className = "copy-row";
    empty.textContent = `${title}: none`;
    fragment.appendChild(empty);
    return fragment;
  }

  values.forEach((value, index) => {
    const score = scoreCopyLine(value, limit);
    const row = document.createElement("div");
    row.className = "copy-row";

    const text = document.createElement("div");
    text.className = "copy-text";
    text.textContent = `${title} ${index + 1}: ${value}`;

    const badge = document.createElement("span");
    badge.className = `pill ${score.state}`;
    badge.textContent = score.label;

    row.append(text, badge);
    fragment.appendChild(row);
  });

  return fragment;
}

function checkCopy() {
  const headlines = splitCopyLines(fields.headlines.value);
  const descriptions = splitCopyLines(fields.descriptions.value);
  const overLimit = [
    ...headlines.map((value) => scoreCopyLine(value, LIMITS.headline)),
    ...descriptions.map((value) => scoreCopyLine(value, LIMITS.description))
  ].filter((score) => score.state === "over").length;

  fields.copyResults.replaceChildren(
    renderCopyGroup("Headline", headlines, LIMITS.headline),
    renderCopyGroup("Description", descriptions, LIMITS.description)
  );

  setStatus(
    fields.copyStatus,
    overLimit === 0 ? "All checked lines fit the character limits." : `${overLimit} line${overLimit === 1 ? "" : "s"} over limit.`,
    overLimit > 0
  );
}

function clearCopy() {
  fields.headlines.value = "";
  fields.descriptions.value = "";
  fields.copyResults.replaceChildren();
  setStatus(fields.copyStatus, "");
}

function wireUi() {
  fields.baseUrl = getElement("base-url");
  fields.source = getElement("utm-source");
  fields.medium = getElement("utm-medium");
  fields.campaign = getElement("utm-campaign");
  fields.term = getElement("utm-term");
  fields.content = getElement("utm-content");
  fields.result = getElement("utm-result");
  fields.utmStatus = getElement("utm-status");
  fields.headlines = getElement("headlines");
  fields.descriptions = getElement("descriptions");
  fields.copyStatus = getElement("copy-status");
  fields.copyResults = getElement("copy-results");

  getElement("build-url").addEventListener("click", generateUrl);
  getElement("copy-url").addEventListener("click", copyGeneratedUrl);
  getElement("reset-url").addEventListener("click", resetUrlFields);
  getElement("check-copy").addEventListener("click", checkCopy);
  getElement("clear-copy").addEventListener("click", clearCopy);

  generateUrl();
  checkCopy();
}

if (window.Office?.onReady) {
  Office.onReady(wireUi);
} else {
  document.addEventListener("DOMContentLoaded", wireUi);
}
