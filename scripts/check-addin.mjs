import { readFile } from "node:fs/promises";

const root = new URL("../", import.meta.url);
const manifest = await readFile(new URL("manifest.xml", root), "utf8");
const html = await readFile(new URL("src/taskpane.html", root), "utf8");
const js = await readFile(new URL("src/taskpane.js", root), "utf8");

const requiredManifestSnippets = [
  'xsi:type="TaskPaneApp"',
  "<ProviderName>AdPages</ProviderName>",
  '<IconUrl DefaultValue="https://localhost:3000/assets/icon-32.png" />',
  '<HighResolutionIconUrl DefaultValue="https://localhost:3000/assets/icon-64.png" />',
  '<Host Name="Workbook" />',
  '<SourceLocation DefaultValue="https://localhost:3000/src/taskpane.html" />',
  "<Permissions>Restricted</Permissions>"
];

for (const snippet of requiredManifestSnippets) {
  if (!manifest.includes(snippet)) {
    throw new Error(`manifest.xml missing required snippet: ${snippet}`);
  }
}

const orderedManifestTags = [
  "<Id>",
  "<Version>",
  "<ProviderName>",
  "<DefaultLocale>",
  "<DisplayName",
  "<Description",
  "<IconUrl",
  "<HighResolutionIconUrl",
  "<SupportUrl",
  "<Hosts>",
  "<Requirements>",
  "<DefaultSettings>",
  "<Permissions>"
];

let previousIndex = -1;
for (const tag of orderedManifestTags) {
  const index = manifest.indexOf(tag);
  if (index === -1) {
    throw new Error(`manifest.xml missing ordered tag: ${tag}`);
  }
  if (index < previousIndex) {
    throw new Error(`manifest.xml tag out of order: ${tag}`);
  }
  previousIndex = index;
}

if (!html.includes("https://appsforoffice.microsoft.com/lib/1/hosted/office.js")) {
  throw new Error("taskpane.html must load the hosted Office.js library.");
}

const disallowedRuntimeCalls = [
  /\bfetch\s*\(/,
  /\bXMLHttpRequest\b/,
  /\bsendBeacon\s*\(/,
  /\bWebSocket\b/,
  /\bEventSource\b/
];

for (const pattern of disallowedRuntimeCalls) {
  if (pattern.test(js)) {
    throw new Error(`taskpane.js contains disallowed network API: ${pattern}`);
  }
}

console.log("Excel add-in scaffold checks passed.");
