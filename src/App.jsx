import React, { useEffect, useMemo, useState } from "react";
import {
  AlignmentType,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  SectionType,
  TextRun,
} from "docx";
import mammoth from "mammoth";
import { motion } from "framer-motion";
import {
  CheckCircle2,
  CreditCard,
  Download,
  FileText,
  FolderOpen,
  LogIn,
  ShieldCheck,
  Sparkles,
  Upload,
  UserCircle2,
  Wand2,
} from "lucide-react";

const HISTORY_STORAGE_KEY = "formatpaper-history-v1";
const OWNER_ACCESS_STORAGE_KEY = "formatpaper-owner-access-v1";
const OWNER_EMAIL = "owner@formatpaper.app";
const OWNER_CODE = "FORMATPAPER-ADMIN-2026";

export default function FormatPaperApp() {
  const brandName = "FormatPaper";

  const styles = {
    report: {
      name: "Report Style",
      description: "Organizes text into report-like sections with clear headings.",
    },
    ieee: {
      name: "IEEE Style",
      description: "Formats content into a more proper IEEE-style paper structure.",
    },
  };

  const sampleInput = `Title: Inventory Control Methods and Operational Efficiency in Retail

Abstract
This paper examines how inventory control methods improve operational efficiency in retail organizations. It focuses on stock monitoring, forecasting, and digital tracking tools used to reduce waste and improve customer satisfaction.

Index Terms
Inventory control, retail operations, operational efficiency, stock management

Introduction
Inventory control plays an important role in improving operational efficiency in retail organizations. Studies by Smith (2022) and Johnson (2021) show that proper stock monitoring reduces waste and improves customer satisfaction.

Related Work
A. Early Studies
Previous studies have examined stock accuracy, barcode systems, and demand planning as drivers of efficiency in retail settings.
B. Recent Systems
Recent digital inventory platforms improved responsiveness and stock visibility.

Methodology
A. Data Collection
This study used secondary data and journal articles to examine inventory control systems in retail stores.
B. Analysis Procedure
The data was reviewed thematically to identify the most common operational efficiency factors.

Results
The findings show that barcode systems, forecasting tools, and staff training improve stock accuracy and sales performance.

Discussion
The results suggest that firms that invest in monitoring systems and staff capability gain better control over inventory movement and service quality.

Conclusion
Effective inventory control supports efficiency, reduces stockouts, and improves overall business performance.

References
Smith, J. (2022). Inventory management in retail systems.
Johnson, P. (2021). Retail stock control and performance.`;

  const [inputText, setInputText] = useState(sampleInput);
  const [targetStyle, setTargetStyle] = useState("report");
  const [outputText, setOutputText] = useState("");
  const [warnings, setWarnings] = useState([]);
  const [copyState, setCopyState] = useState("idle");
  const [keepWording, setKeepWording] = useState(true);
  const [smartMode, setSmartMode] = useState(true);
  const [smartInsights, setSmartInsights] = useState([]);
  const [exportState, setExportState] = useState("idle");
  const [authorName, setAuthorName] = useState("Sultan Example");
  const [authorAffiliation, setAuthorAffiliation] = useState("Ulster University");
  const [authorDepartment, setAuthorDepartment] = useState("School of Tech & Business");
  const [authorEmail, setAuthorEmail] = useState("sultan@example.com");
  const [uploadState, setUploadState] = useState("idle");
  const [uploadMessage, setUploadMessage] = useState("Upload a .docx or .txt file to populate the editor.");
  const [activeView, setActiveView] = useState("home");
  const [isSignedIn, setIsSignedIn] = useState(false);
  const [plan, setPlan] = useState("free");
  const [ownerMode, setOwnerMode] = useState(false);
  const [loginEmail, setLoginEmail] = useState("");
  const [adminCode, setAdminCode] = useState("");
  const [accessMessage, setAccessMessage] = useState("Enter the owner email and admin code to unlock Pro owner access.");
  const [projectHistory, setProjectHistory] = useState([]);
  const [selectedHistoryId, setSelectedHistoryId] = useState(null);

  const testCases = {
    messy: `Title: Effects of Inventory Systems on Retail Efficiency

Abstract
This study looks at inventory systems in shops and why they matter.

Index Terms
inventory, retail, efficiency

Introduction
inventory systems are useful in shops. Smith (2022) said they help a lot.

Methodology
A. Sample Selection
The study used 12 articles.
B. Review Process
Each article was compared by theme.

Results
barcode tools reduced waste and improved stock accuracy.

Conclusion
inventory systems improve efficiency.

References
Smith, J. (2022). Inventory systems in retail.`,
    missingSections: `Title: Retail Stock Control Study

Introduction
Stock control affects performance in retail firms.

Results
The study found that better forecasting reduced waste.`,
    unusualReferences: `Title: Smart Retail Tracking

Abstract
This paper explores digital stock systems.

Index Terms
retail analytics, stock monitoring

Introduction
Tracking tools improve decisions (Brown, 2021).

Discussion
Managers benefit from real-time data.

Conclusion
Digital tools support better retail control.

References
Brown J 2021 Smart retail tracking journal article
Nguyen, T. (2020). Data-driven stock visibility.`
  };

  const sectionNames = useMemo(
    () => [
      "abstract",
      "index terms",
      "keywords",
      "introduction",
      "related work",
      "literature review",
      "background",
      "method",
      "methodology",
      "materials and methods",
      "results",
      "findings",
      "experiments",
      "discussion",
      "conclusion",
      "recommendations",
      "references",
    ],
    []
  );

  useEffect(() => {
    if (typeof window === "undefined") return;
    try {
      const raw = window.localStorage.getItem(HISTORY_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) setProjectHistory(parsed);
      }
      const ownerRaw = window.localStorage.getItem(OWNER_ACCESS_STORAGE_KEY);
      if (ownerRaw === "enabled") {
        setOwnerMode(true);
        setIsSignedIn(true);
        setPlan("pro");
        setAccessMessage("Owner access restored on this browser.");
      }
    } catch (error) {
      console.error(error);
    }
  }, []);

  useEffect(() => {
    if (typeof window === "undefined") return;
    try {
      window.localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(projectHistory));
    } catch (error) {
      console.error(error);
    }
  }, [projectHistory]);

  useEffect(() => {
    if (typeof window === "undefined") return;
    try {
      if (ownerMode) {
        window.localStorage.setItem(OWNER_ACCESS_STORAGE_KEY, "enabled");
      } else {
        window.localStorage.removeItem(OWNER_ACCESS_STORAGE_KEY);
      }
    } catch (error) {
      console.error(error);
    }
  }, [ownerMode]);

  function normalizeLines(text) {
    return String(text || "")
      .replace(/\r/g, "")
      .split("\n")
      .map((line) => line.trim())
      .filter((line, index, arr) => !(line === "" && arr[index - 1] === ""));
  }

  function extractSections(text) {
    const lines = normalizeLines(text);
    const joined = lines.join("\n");
    const sections = { body: [] };
    let current = "body";

    for (const line of lines) {
      const lower = line.toLowerCase().replace(/:$/, "");
      if (sectionNames.includes(lower)) {
        current = lower;
        if (!sections[current]) sections[current] = [];
        continue;
      }

      if (!sections[current]) sections[current] = [];
      if (!/^title\s*:/i.test(line)) sections[current].push(line);
    }

    let title = "Converted Document";
    const titleMatch = joined.match(/(?:^|\n)title:\s*(.+)/i);
    if (titleMatch) title = titleMatch[1].trim();

    return { title, sections };
  }

  function convertAuthorDateToIEEE(text, existingMap = new Map()) {
    const seen = new Map(existingMap);
    let counter = seen.size + 1;

    const converted = String(text || "").replace(/\(([A-Z][A-Za-z\-']+),\s*(\d{4})\)/g, (_, author, year) => {
      const key = author + "-" + year;
      if (!seen.has(key)) {
        seen.set(key, counter);
        counter += 1;
      }
      return `[${seen.get(key)}]`;
    });

    return { converted, citationMap: seen };
  }

  function convertReferencesToIEEE(referenceLines, citationMap) {
    const refs = (referenceLines || []).filter(Boolean);
    if (!refs.length) return [];

    return refs.map((ref, index) => {
      const match = ref.match(/^([A-Za-z\-']+),\s*([A-Z])\.\s*\((\d{4})\)\.\s*(.+)$/);
      if (match) {
        const [, surname, initial, year, title] = match;
        const key = surname + "-" + year;
        const num = citationMap.get(key) || index + 1;
        return `[${num}] ${initial}. ${surname}, "${title.replace(/\.$/, "")}," ${year}.`;
      }
      return `[${index + 1}] ${ref}`;
    });
  }

  function extractSubsections(text) {
    const source = String(text || "").replace(/\r/g, "").trim();
    if (!source) return { body: "", subsections: [] };

    const lines = source.split("\n").map((line) => line.trim()).filter(Boolean);
    const headingPattern = /^((?:[A-Z]|\d+)[.)])\s+(.+)$/;
    const subsections = [];
    const bodyLines = [];
    let current = null;

    for (const line of lines) {
      const match = line.match(headingPattern);
      if (match) {
        if (current) subsections.push(current);
        current = {
          label: match[1].endsWith(")") ? match[1].replace(/\)$/, ".") : match[1],
          heading: match[2].trim(),
          contentLines: [],
        };
      } else if (current) {
        current.contentLines.push(line);
      } else {
        bodyLines.push(line);
      }
    }

    if (current) subsections.push(current);

    return {
      body: bodyLines.join("\n").trim(),
      subsections: subsections.map((sub) => ({
        label: sub.label,
        heading: sub.heading,
        content: sub.contentLines.join(" ").trim(),
      })),
    };
  }

  function buildStructuredContent(text) {
    const { title, sections } = extractSections(text);
    const abstractText = (sections.abstract || []).join(" ").trim();
    const indexTermsText = (sections["index terms"] || sections.keywords || []).join(", ").trim();
    const reportIntro = (sections.introduction || sections.body || []).join("\n").trim();
    const relatedWork = (sections["related work"] || sections["literature review"] || sections.background || []).join("\n").trim();
    const methodology = (sections.method || sections.methodology || sections["materials and methods"] || []).join("\n").trim();
    const results = (sections.results || sections.findings || sections.experiments || []).join("\n").trim();
    const discussion = (sections.discussion || []).join("\n").trim();
    const conclusion = (sections.conclusion || sections.recommendations || []).join("\n").trim();
    const references = sections.references || [];

    const reportSections = [
      { heading: "1. Introduction", content: reportIntro || "Add your introduction here." },
      ...(relatedWork ? [{ heading: "2. Related Work / Literature Review", content: relatedWork }] : []),
      { heading: relatedWork ? "3. Methodology" : "2. Methodology", content: methodology || "Add your methodology here." },
      { heading: relatedWork ? "4. Findings / Results" : "3. Findings / Results", content: results || "Add your findings here." },
      ...(discussion ? [{ heading: relatedWork ? "5. Discussion" : "4. Discussion", content: discussion }] : []),
      {
        heading: discussion ? (relatedWork ? "6. Conclusion" : "5. Conclusion") : relatedWork ? "5. Conclusion" : "4. Conclusion",
        content: conclusion || "Add your conclusion here.",
      },
    ];

    const ieeeBaseSections = [
      { heading: "I. INTRODUCTION", content: reportIntro },
      { heading: "II. RELATED WORK", content: relatedWork },
      { heading: "III. METHODOLOGY", content: methodology },
      { heading: "IV. EXPERIMENTS AND RESULTS", content: results },
      { heading: "V. DISCUSSION", content: discussion },
      { heading: "VI. CONCLUSION", content: conclusion },
    ].filter((section) => section.content);

    let globalMap = new Map();
    const ieeeSections = ieeeBaseSections.map((section) => {
      const converted = convertAuthorDateToIEEE(section.content, globalMap);
      globalMap = converted.citationMap;
      const subsectionData = extractSubsections(converted.converted);
      return {
        heading: section.heading,
        content: subsectionData.body,
        subsections: subsectionData.subsections,
      };
    });

    const ieeeReferences = convertReferencesToIEEE(references, globalMap);

    return {
      title,
      abstractText: abstractText || "Add a short summary of the work here.",
      indexTermsText: indexTermsText || "Add keywords here",
      reportSections,
      references,
      ieeeSections,
      ieeeReferences,
      author: {
        name: authorName.trim() || "Author Name",
        department: authorDepartment.trim(),
        affiliation: authorAffiliation.trim(),
        email: authorEmail.trim() || "author@email.com",
      },
    };
  }

  function analyzeDocument(text) {
    const { title, sections } = extractSections(text);
    const documentWarnings = [];

    if (!title || title === "Converted Document") documentWarnings.push("No clear title was found. Add a line like 'Title: Your Topic'.");
    if (!(sections.abstract || []).length) documentWarnings.push("Abstract is missing.");
    if (targetStyle === "ieee" && !(sections["index terms"] || sections.keywords || []).length) documentWarnings.push("Index Terms are missing for IEEE output.");
    if (targetStyle === "ieee" && !authorName.trim()) documentWarnings.push("Author name is missing for the IEEE front page block.");
    if (targetStyle === "ieee" && !authorAffiliation.trim()) documentWarnings.push("Affiliation is missing for the IEEE front page block.");
    if (!((sections.introduction || []).length || (sections.body || []).length)) documentWarnings.push("Introduction content is missing.");
    if (!(sections.references || []).length) documentWarnings.push("References section is missing.");

    const referenceLines = sections.references || [];
    const malformedRefs = referenceLines.filter((ref) => !/^([A-Za-z\-']+),\s*([A-Z])\.\s*\((\d{4})\)\.\s*(.+)$/.test(ref));
    if (malformedRefs.length) documentWarnings.push("Some references do not match the simple expected pattern: Surname, I. (Year). Title.");

    const citations = String(text || "").match(/\(([A-Z][A-Za-z\-']+),\s*(\d{4})\)/g) || [];
    if (citations.length === 0 && targetStyle === "ieee") documentWarnings.push("No author-date citations were found to convert into IEEE numbering.");

    return documentWarnings;
  }

  function buildSmartInsights(text) {
    const { sections } = extractSections(text);
    const insights = [];
    const hasIntro = ((sections.introduction || []).join(" ") || (sections.body || []).join(" ")).trim();
    const hasMethod = (sections.method || sections.methodology || sections["materials and methods"] || []).join(" ").trim();
    const hasResults = (sections.results || sections.findings || sections.experiments || []).join(" ").trim();
    const hasDiscussion = (sections.discussion || []).join(" ").trim();
    const hasConclusion = (sections.conclusion || sections.recommendations || []).join(" ").trim();
    const hasReferences = (sections.references || []).length;

    if (hasIntro && !hasMethod) insights.push("A methodology section may be needed if your assignment explains how the work or study was carried out.");
    if (hasMethod && !hasResults) insights.push("You have methodology content but no clear results section detected.");
    if (hasResults && !hasDiscussion) insights.push("You may want a discussion section to explain the meaning of the findings.");
    if (hasResults && !hasConclusion) insights.push("A conclusion section is likely needed to close the paper clearly.");
    if (!hasReferences) insights.push("References are missing, so citation formatting cannot be completed properly.");

    const subsectionMatches = String(text || "").match(/(?:^|\n)\s*(?:[A-Z]|\d+)[.)]\s+.+/gm) || [];
    if (subsectionMatches.length) insights.push("Subsection headings were detected directly from your text and will be preserved in the output.");

    const citationMatches = String(text || "").match(/\(([A-Z][A-Za-z\-']+),\s*(\d{4})\)/g) || [];
    if (targetStyle === "ieee" && citationMatches.length) insights.push("Author-date citations were found and can be renumbered into IEEE citation brackets.");

    return insights;
  }

  function buildReportOutput(text) {
    const structured = buildStructuredContent(text);
    return [
      structured.title,
      "",
      "Abstract",
      structured.abstractText,
      "",
      ...structured.reportSections.flatMap((section) => [section.heading, section.content, ""]),
      "References",
      ...(structured.references.length ? structured.references : ["Add your references here."]),
    ].join("\n");
  }

  function buildIEEEOutput(text) {
    const structured = buildStructuredContent(text);
    const affiliationLine = [structured.author.department, structured.author.affiliation].filter(Boolean).join(", ");
    return [
      structured.title,
      structured.author.name,
      affiliationLine || "Department, Affiliation",
      structured.author.email,
      "",
      "Abstract—" + structured.abstractText,
      "",
      "Index Terms—" + structured.indexTermsText,
      "",
      ...structured.ieeeSections.flatMap((section) => [
        section.heading,
        ...(section.content ? [section.content] : []),
        ...section.subsections.flatMap((sub) => [sub.label + " " + sub.heading, ...(sub.content ? [sub.content] : [])]),
        "",
      ]),
      "REFERENCES",
      ...(structured.ieeeReferences.length ? structured.ieeeReferences : ["[1] Add your references here."]),
    ].join("\n");
  }

  function saveProjectHistory() {
    const { title } = extractSections(inputText);
    const entry = {
      id: Date.now().toString(),
      title,
      targetStyle,
      createdAt: new Date().toLocaleString(),
      inputText,
      outputText,
      warnings,
      smartInsights,
    };
    setProjectHistory((prev) => [entry, ...prev].slice(0, 12));
    setSelectedHistoryId(entry.id);
    setActiveView("dashboard");
  }

  function loadHistoryItem(id) {
    const item = projectHistory.find((entry) => entry.id === id);
    if (!item) return;
    setSelectedHistoryId(id);
    setInputText(item.inputText);
    setOutputText(item.outputText || "");
    setTargetStyle(item.targetStyle || "report");
    setWarnings(item.warnings || []);
    setSmartInsights(item.smartInsights || []);
    setActiveView("app");
  }

  function removeHistoryItem(id) {
    setProjectHistory((prev) => prev.filter((entry) => entry.id !== id));
    if (selectedHistoryId === id) setSelectedHistoryId(null);
  }

  async function handleFileUpload(event) {
    const input = event.target;
    const file = input.files?.[0];
    if (!file) return;

    const name = file.name.toLowerCase();
    setUploadState("loading");
    setUploadMessage("Reading file...");

    try {
      if (name.endsWith(".txt")) {
        const text = await file.text();
        setInputText(text);
        setUploadState("success");
        setUploadMessage("Text file loaded into the editor.");
      } else if (name.endsWith(".docx")) {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        const cleaned = result.value.replace(/\r/g, "").trim();
        setInputText(cleaned || sampleInput);
        setUploadState("success");
        setUploadMessage("Word document loaded into the editor.");
      } else {
        setUploadState("error");
        setUploadMessage("Unsupported file type. Please upload a .docx or .txt file.");
      }
    } catch (error) {
      console.error(error);
      setUploadState("error");
      setUploadMessage("Could not read that file. Try another .docx or .txt file.");
    } finally {
      input.value = "";
    }
  }

  function enableOwnerAccess() {
    const emailOk = loginEmail.trim().toLowerCase() === OWNER_EMAIL.toLowerCase();
    const codeOk = adminCode.trim() === OWNER_CODE;

    if (emailOk && codeOk) {
      setOwnerMode(true);
      setIsSignedIn(true);
      setPlan("pro");
      setAccessMessage("Owner access enabled. Pro is fully unlocked on this browser.");
      setAdminCode("");
      setActiveView("dashboard");
      return;
    }

    setAccessMessage("Incorrect owner email or admin code.");
  }

  function disableOwnerAccess() {
    setOwnerMode(false);
    setPlan("free");
    setAccessMessage("Owner access disabled.");
  }

  function loadTestCase(testKey) {
    const nextText = testCases[testKey];
    if (!nextText) return;
    setInputText(nextText);
    setWarnings([]);
    setSmartInsights([]);
    setOutputText("");
    setActiveView("app");
  }

  function handleConvert() {
    const nextWarnings = analyzeDocument(inputText);
    const nextInsights = smartMode ? buildSmartInsights(inputText) : [];
    const nextOutput = targetStyle === "ieee" ? buildIEEEOutput(inputText) : buildReportOutput(inputText);
    setWarnings(nextWarnings);
    setSmartInsights(nextInsights);
    setOutputText(nextOutput);
    setActiveView("app");
  }

  async function handleCopy() {
    if (!outputText) return;
    try {
      await navigator.clipboard.writeText(outputText);
      setCopyState("copied");
      window.setTimeout(() => setCopyState("idle"), 1500);
    } catch {
      setCopyState("error");
      window.setTimeout(() => setCopyState("idle"), 1500);
    }
  }

  function handleDownloadTxt() {
    if (!outputText) return;
    const filename = targetStyle === "ieee" ? "converted-ieee.txt" : "converted-report.txt";
    const blob = new Blob([outputText], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    link.click();
    URL.revokeObjectURL(url);
  }

  function escapeHtml(value) {
    return String(value || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function buildExportHtml() {
    const structured = buildStructuredContent(inputText);
    const renderParagraph = (text, style) => `<p style="${style}">${escapeHtml(text)}</p>`;
    const renderHeading = (tag, text, style) => `<${tag} style="${style}">${escapeHtml(text)}</${tag}>`;

    if (targetStyle === "ieee") {
      const frontMatter = [
        renderHeading("h1", structured.title, "font-size:18px;text-align:center;margin:0 0 10px 0;font-weight:700;"),
        renderParagraph(structured.author.name, "font-size:10pt;text-align:center;margin:0 0 3px 0;line-height:1.2;"),
        renderParagraph([structured.author.department, structured.author.affiliation].filter(Boolean).join(", "), "font-size:10pt;text-align:center;margin:0 0 3px 0;line-height:1.2;"),
        renderParagraph(structured.author.email, "font-size:10pt;text-align:center;margin:0 0 10px 0;line-height:1.2;"),
        renderParagraph("Abstract—" + structured.abstractText, "margin:0 0 8px 0;line-height:1.35;font-size:10pt;text-align:justify;"),
        renderParagraph("Index Terms—" + structured.indexTermsText, "margin:0 0 10px 0;line-height:1.35;font-size:10pt;text-align:justify;"),
      ].join("");

      const body = [
        ...structured.ieeeSections.flatMap((section) => [
          renderHeading("h2", section.heading, "font-size:10pt;margin:12px 0 6px 0;font-weight:700;break-after:avoid;"),
          ...(section.content ? [renderParagraph(section.content, "margin:0 0 8px 0;line-height:1.35;font-size:10pt;text-align:justify;white-space:pre-line;")] : []),
          ...section.subsections.flatMap((sub) => [
            renderParagraph(sub.label + " " + sub.heading, "margin:8px 0 4px 0;line-height:1.35;font-size:10pt;font-weight:700;text-align:justify;"),
            ...(sub.content ? [renderParagraph(sub.content, "margin:0 0 8px 0;line-height:1.35;font-size:10pt;text-align:justify;")] : []),
          ]),
        ]),
        renderHeading("h2", "REFERENCES", "font-size:10pt;margin:12px 0 6px 0;font-weight:700;break-after:avoid;"),
        ...(structured.ieeeReferences.length ? structured.ieeeReferences : ["[1] Add your references here."]).map((ref) => renderParagraph(ref, "margin:0 0 6px 0;line-height:1.25;font-size:9pt;padding-left:18px;text-indent:-18px;")),
      ].join("");

      return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>${brandName} IEEE Export</title>
<style>
  body { font-family: "Times New Roman", serif; color: #000; margin: 0; }
  .page { max-width: 850px; margin: 0 auto; padding: 18mm 16mm; }
  .front { margin-bottom: 10px; }
  .columns { column-count: 2; column-gap: 22px; }
  h1, h2, p { break-inside: avoid; }
  @page { size: A4; margin: 16mm; }
</style>
</head>
<body>
  <div class="page">
    <div class="front">${frontMatter}</div>
    <div class="columns">${body}</div>
  </div>
</body>
</html>`;
    }

    const reportBody = [
      renderHeading("h1", structured.title, "font-size:18px;text-align:center;margin:0 0 16px 0;font-weight:700;"),
      renderParagraph("Abstract", "margin:0 0 6px 0;line-height:1.35;font-size:10pt;font-weight:700;"),
      renderParagraph(structured.abstractText, "margin:0 0 10px 0;line-height:1.35;font-size:10pt;text-align:justify;"),
      ...structured.reportSections.flatMap((section) => [
        renderHeading("h2", section.heading, "font-size:10pt;margin:12px 0 6px 0;font-weight:700;break-after:avoid;"),
        renderParagraph(section.content, "margin:0 0 8px 0;line-height:1.35;font-size:10pt;text-align:justify;white-space:pre-line;"),
      ]),
      renderHeading("h2", "References", "font-size:10pt;margin:12px 0 6px 0;font-weight:700;break-after:avoid;"),
      ...(structured.references.length ? structured.references : ["Add your references here."]).map((ref) => renderParagraph(ref, "margin:0 0 6px 0;line-height:1.25;font-size:9pt;")),
    ].join("");

    return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8" />
<title>${brandName} Report Export</title>
<style>
  body { font-family: "Times New Roman", serif; color: #000; margin: 0; }
  .page { max-width: 850px; margin: 0 auto; padding: 18mm 16mm; }
  h1, h2, p { break-inside: avoid; }
  @page { size: A4; margin: 16mm; }
</style>
</head>
<body>
  <div class="page">${reportBody}</div>
</body>
</html>`;
  }

  function createBodyParagraph(text, options = {}) {
    return new Paragraph({
      spacing: options.spacing || { after: 90, line: 276 },
      alignment: options.alignment || AlignmentType.JUSTIFIED,
      indent: options.indent,
      keepNext: options.keepNext || false,
      children: [new TextRun({ text, font: "Times New Roman", size: options.size || 20, bold: options.bold || false })],
    });
  }

  function buildIeeeDocxSections(structured) {
    const frontChildren = [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 }, keepNext: true, children: [new TextRun({ text: structured.title, bold: true, size: 26, font: "Times New Roman" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 30 }, keepNext: true, children: [new TextRun({ text: structured.author.name, size: 18, font: "Times New Roman" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 30 }, keepNext: true, children: [new TextRun({ text: [structured.author.department, structured.author.affiliation].filter(Boolean).join(", "), size: 18, font: "Times New Roman" })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, keepNext: true, children: [new TextRun({ text: structured.author.email, size: 18, font: "Times New Roman" })] }),
      createBodyParagraph("Abstract—" + structured.abstractText, { size: 20, spacing: { after: 80, line: 240 } }),
      createBodyParagraph("Index Terms—" + structured.indexTermsText, { size: 20, spacing: { after: 120, line: 240 } }),
    ];

    const bodyChildren = [
      ...structured.ieeeSections.flatMap((section) => [
        new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 120, after: 60 }, keepNext: true, children: [new TextRun({ text: section.heading, bold: true, size: 20, font: "Times New Roman", allCaps: true })] }),
        ...(section.content ? [createBodyParagraph(section.content, { size: 20, spacing: { after: 80, line: 240 } })] : []),
        ...section.subsections.flatMap((sub) => [
          new Paragraph({ spacing: { before: 70, after: 20, line: 240 }, keepNext: true, children: [new TextRun({ text: sub.label + " " + sub.heading, bold: true, size: 20, font: "Times New Roman" })] }),
          ...(sub.content ? [createBodyParagraph(sub.content, { size: 20, spacing: { after: 70, line: 240 } })] : []),
        ]),
      ]),
      new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 120, after: 60 }, keepNext: true, children: [new TextRun({ text: "REFERENCES", bold: true, size: 20, font: "Times New Roman", allCaps: true })] }),
      ...(structured.ieeeReferences.length ? structured.ieeeReferences : ["[1] Add your references here."]).map((ref) => new Paragraph({ spacing: { after: 50, line: 220 }, indent: { left: 360, hanging: 360 }, children: [new TextRun({ text: ref, size: 18, font: "Times New Roman" })] })),
    ];

    return [
      { properties: { page: { margin: { top: 720, right: 720, bottom: 720, left: 720 } }, type: SectionType.CONTINUOUS }, children: frontChildren },
      { properties: { page: { margin: { top: 720, right: 720, bottom: 720, left: 720 } }, column: { count: 2, space: 708, equalWidth: true }, type: SectionType.CONTINUOUS }, children: bodyChildren },
    ];
  }

  function buildReportDocxSections(structured) {
    const children = [
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 160 }, keepNext: true, children: [new TextRun({ text: structured.title, bold: true, size: 26, font: "Times New Roman" })] }),
      new Paragraph({ spacing: { after: 40, line: 240 }, keepNext: true, children: [new TextRun({ text: "Abstract", bold: true, size: 20, font: "Times New Roman" })] }),
      createBodyParagraph(structured.abstractText, { size: 20, spacing: { after: 100, line: 240 } }),
      ...structured.reportSections.flatMap((section) => [
        new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 120, after: 60 }, keepNext: true, children: [new TextRun({ text: section.heading, bold: true, size: 20, font: "Times New Roman" })] }),
        createBodyParagraph(section.content, { size: 20, spacing: { after: 80, line: 240 } }),
      ]),
      new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { before: 120, after: 60 }, keepNext: true, children: [new TextRun({ text: "References", bold: true, size: 20, font: "Times New Roman" })] }),
      ...(structured.references.length ? structured.references : ["Add your references here."]).map((ref) => createBodyParagraph(ref, { size: 18, spacing: { after: 50, line: 220 } })),
    ];

    return [{ properties: { page: { margin: { top: 900, right: 900, bottom: 900, left: 900 } } }, children }];
  }

  async function handleDownloadWord() {
    if (!outputText) return;
    setExportState("word");
    try {
      const structured = buildStructuredContent(inputText);
      const doc = new Document({
        styles: { default: { document: { run: { font: "Times New Roman", size: 20 }, paragraph: { spacing: { line: 240, after: 80 } } } } },
        sections: targetStyle === "ieee" ? buildIeeeDocxSections(structured) : buildReportDocxSections(structured),
      });
      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = targetStyle === "ieee" ? "converted-ieee.docx" : "converted-report.docx";
      link.click();
      URL.revokeObjectURL(url);
    } catch (error) {
      console.error(error);
    } finally {
      window.setTimeout(() => setExportState("idle"), 1200);
    }
  }

  function handlePrintPdf() {
    if (!outputText) return;
    setExportState("pdf");
    const html = buildExportHtml();
    const printWindow = window.open("", "_blank", "width=1000,height=800");
    if (!printWindow) {
      setExportState("idle");
      return;
    }
    printWindow.document.open();
    printWindow.document.write(html);
    printWindow.document.close();
    printWindow.focus();
    window.setTimeout(() => {
      printWindow.print();
      setExportState("idle");
    }, 500);
  }

  const features = [
    "Upload .docx or .txt",
    "Convert to IEEE or report style",
    "Export to .docx, .txt, or PDF",
    "Detect topic-based subsection headings",
    "Preserve your own wording",
    "Smart structure checks without writing content",
  ];

  const steps = [
    { icon: Upload, title: "Upload or paste", text: "Bring in a draft from Word, text, or direct paste." },
    { icon: Wand2, title: "Choose a format", text: "Switch between report style and IEEE style in one click." },
    { icon: Download, title: "Export cleanly", text: "Download a polished version for review or submission prep." },
  ];

  const plans = [
    {
      key: "free",
      name: "Free",
      price: "£0",
      tagline: "Good for quick formatting practice",
      features: ["Basic converter", "Smart structure checks", "TXT and PDF export"],
    },
    {
      key: "pro",
      name: "Pro",
      price: "£6/mo",
      tagline: "For students using it regularly",
      features: ["Project history", "DOCX export", "Priority templates"],
    },
  ];

  const effectivePlan = ownerMode ? "pro" : plan;

  const statCards = [
    { label: "Saved projects", value: String(projectHistory.length) },
    { label: "Current plan", value: effectivePlan === "pro" ? "Pro" : "Free" },
    { label: "Signed in", value: isSignedIn ? "Yes" : "No" },
  ];

  const selectedHistory = projectHistory.find((entry) => entry.id === selectedHistoryId) || null;
  const proUnlocked = effectivePlan === "pro";

  return (
    <div className="min-h-screen bg-gradient-to-b from-blue-50 via-white to-white text-blue-950">
      <div className="mx-auto max-w-7xl px-6 py-8">
        <header className="mb-8 flex flex-col gap-4 rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/60 md:flex-row md:items-center md:justify-between">
          <div className="flex items-center gap-3">
            <div className="flex h-12 w-12 items-center justify-center rounded-2xl bg-blue-900 text-white shadow-md shadow-blue-900/30">
              <FileText className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-2xl font-bold">{brandName}</h1>
              <p className="text-sm text-blue-700">Academic formatting for students</p>
            </div>
          </div>

          <div className="flex flex-wrap gap-2">
            {[
              ["home", "Home"],
              ["app", "Converter"],
              ["dashboard", "Dashboard"],
              ["pricing", "Pricing"],
            ].map(([key, label]) => (
              <button
                key={key}
                onClick={() => setActiveView(key)}
                className={`rounded-2xl px-4 py-2 text-sm font-medium transition ${
                  activeView === key
                    ? "bg-blue-900 text-white shadow-md shadow-blue-900/20"
                    : "border border-blue-200 bg-white text-blue-800 hover:bg-blue-50"
                }`}
              >
                {label}
              </button>
            ))}
            <button
              onClick={() => {
                if (ownerMode) {
                  setActiveView("dashboard");
                  return;
                }
                setActiveView("dashboard");
              }}
              className={`rounded-2xl px-4 py-2 text-sm font-medium transition ${
                ownerMode ? "bg-blue-900 text-white" : isSignedIn ? "bg-blue-100 text-blue-900" : "border border-blue-200 bg-white text-blue-800 hover:bg-blue-50"
              }`}
            >
              {ownerMode ? "Owner access" : isSignedIn ? "Signed in" : "Access"}
            </button>
          </div>
        </header>

        {activeView === "home" && (
          <div className="space-y-8">
            <motion.section initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} className="grid gap-6 rounded-[34px] border border-blue-100 bg-white p-8 shadow-xl shadow-blue-100/50 lg:grid-cols-[1.15fr_0.85fr]">
              <div>
                <div className="mb-4 inline-flex items-center gap-2 rounded-full bg-blue-100 px-3 py-1 text-sm text-blue-800">
                  <Sparkles className="h-4 w-4" />
                  Built for students who struggle with formatting
                </div>
                <h2 className="max-w-2xl text-4xl font-bold leading-tight text-blue-950">Paste your academic work, choose the style, and export a cleaner version in minutes.</h2>
                <p className="mt-4 max-w-2xl text-base text-blue-700">
                  {brandName} helps students convert drafts into report style or IEEE format without rewriting their ideas. It focuses on structure, layout, citations, and export readiness.
                </p>
                <div className="mt-6 flex flex-wrap gap-3">
                  <button onClick={() => setActiveView("app")} className="rounded-2xl bg-blue-900 px-5 py-3 text-sm font-medium text-white shadow-md shadow-blue-900/20">
                    Open converter
                  </button>
                  <button onClick={() => { setActiveView("app"); loadTestCase("messy"); }} className="rounded-2xl border border-blue-200 px-5 py-3 text-sm font-medium text-blue-800 hover:bg-blue-50">
                    Try sample draft
                  </button>
                </div>
                <div className="mt-8 grid gap-3 sm:grid-cols-2">
                  {features.map((feature) => (
                    <div key={feature} className="flex items-center gap-3 rounded-2xl border border-blue-100 bg-blue-50/40 p-3 text-sm text-blue-800">
                      <CheckCircle2 className="h-4 w-4" />
                      {feature}
                    </div>
                  ))}
                </div>
              </div>

              <div className="rounded-[30px] border border-blue-100 bg-gradient-to-b from-blue-50 to-white p-5">
                <div className="rounded-3xl border border-blue-100 bg-white p-5 shadow-md shadow-blue-100/50">
                  <div className="mb-3 flex items-center justify-between">
                    <span className="text-sm font-semibold text-blue-950">Live product snapshot</span>
                    <span className="rounded-full bg-emerald-100 px-2 py-1 text-xs text-emerald-700">Ready</span>
                  </div>
                  <div className="space-y-3 text-sm text-blue-700">
                    <div className="rounded-2xl border border-blue-100 p-3">Choose report style or IEEE style</div>
                    <div className="rounded-2xl border border-blue-100 p-3">Upload .docx or .txt drafts</div>
                    <div className="rounded-2xl border border-blue-100 p-3">Get structure checks and export to Word or PDF</div>
                  </div>
                </div>
                <div className="mt-4 rounded-3xl bg-blue-900 p-5 text-white shadow-md shadow-blue-900/20">
                  <p className="text-sm uppercase tracking-wide text-blue-200">Best use case</p>
                  <p className="mt-2 text-lg font-semibold">A student formatting assistant, not an essay writer.</p>
                  <p className="mt-2 text-sm text-blue-100">That makes it more useful academically and safer for coursework workflows.</p>
                </div>
              </div>
            </motion.section>

            <section className="grid gap-6 md:grid-cols-3">
              {steps.map(({ icon: Icon, title, text }) => (
                <div key={title} className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <div className="mb-4 flex h-12 w-12 items-center justify-center rounded-2xl bg-blue-900 text-white">
                    <Icon className="h-5 w-5" />
                  </div>
                  <h3 className="text-lg font-semibold text-blue-950">{title}</h3>
                  <p className="mt-2 text-sm text-blue-700">{text}</p>
                </div>
              ))}
            </section>
          </div>
        )}

        {activeView === "app" && (
          <div className="space-y-6">
            <div className="grid gap-4 rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40 md:grid-cols-4">
              <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4">
                <div className="text-sm font-semibold text-blue-950">Conversion mode</div>
                <div className="mt-2 text-sm text-blue-700">Formatting-focused tool for pasted academic text and cleaner submission exports.</div>
              </div>
              <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4">
                <div className="text-sm font-semibold text-blue-950">Wording protection</div>
                <label className="mt-2 flex items-center gap-2 text-sm text-blue-800">
                  <input type="checkbox" checked={keepWording} onChange={(e) => setKeepWording(e.target.checked)} />
                  Keep original wording unchanged
                </label>
              </div>
              <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4">
                <div className="text-sm font-semibold text-blue-950">Smart assist</div>
                <label className="mt-2 flex items-center gap-2 text-sm text-blue-800">
                  <input type="checkbox" checked={smartMode} onChange={(e) => setSmartMode(e.target.checked)} />
                  Suggest structure issues only
                </label>
              </div>
              <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4">
                <div className="text-sm font-semibold text-blue-950">Quick actions</div>
                <div className="mt-2 flex flex-wrap gap-2">
                  <button onClick={handleCopy} className="rounded-xl border border-blue-200 px-3 py-2 text-sm text-blue-800 hover:bg-blue-50">{copyState === "copied" ? "Copied" : copyState === "error" ? "Copy failed" : "Copy output"}</button>
                  <button onClick={handleDownloadTxt} className="rounded-xl border border-blue-200 px-3 py-2 text-sm text-blue-800 hover:bg-blue-50">Download .txt</button>
                  <button onClick={handleDownloadWord} className="rounded-xl border border-blue-200 px-3 py-2 text-sm text-blue-800 hover:bg-blue-50">{exportState === "word" ? "Preparing .docx..." : "Export .docx"}</button>
                  <button onClick={handlePrintPdf} className="rounded-xl border border-blue-200 px-3 py-2 text-sm text-blue-800 hover:bg-blue-50">{exportState === "pdf" ? "Opening PDF print..." : "Export PDF"}</button>
                </div>
              </div>
            </div>

            <div className="grid gap-6 lg:grid-cols-[1fr_1.35fr]">
              <div className="space-y-6">
                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h2 className="text-xl font-semibold text-blue-950">Upload document</h2>
                  <div className="mt-4 grid gap-4 md:grid-cols-[1fr_auto] md:items-center">
                    <div>
                      <p className="text-sm text-blue-700">Upload a .docx or .txt file and the content will be placed into the editor for conversion.</p>
                      <p className={`mt-2 text-sm ${uploadState === "error" ? "text-red-600" : uploadState === "success" ? "text-emerald-600" : uploadState === "loading" ? "text-blue-600" : "text-blue-600/70"}`}>{uploadMessage}</p>
                    </div>
                    <label className="inline-flex cursor-pointer items-center justify-center rounded-2xl border border-blue-200 px-4 py-3 text-sm font-medium text-blue-800 hover:bg-blue-50">
                      Choose file
                      <input type="file" accept=".docx,.txt" onChange={handleFileUpload} className="hidden" />
                    </label>
                  </div>
                </div>

                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h2 className="text-xl font-semibold text-blue-950">IEEE front page details</h2>
                  <div className="mt-4 grid gap-4 md:grid-cols-2">
                    <input value={authorName} onChange={(e) => setAuthorName(e.target.value)} placeholder="Author name" className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500" />
                    <input value={authorEmail} onChange={(e) => setAuthorEmail(e.target.value)} placeholder="Author email" className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500" />
                    <input value={authorDepartment} onChange={(e) => setAuthorDepartment(e.target.value)} placeholder="Department or school" className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500" />
                    <input value={authorAffiliation} onChange={(e) => setAuthorAffiliation(e.target.value)} placeholder="University or affiliation" className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500" />
                  </div>
                </div>

                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h2 className="text-xl font-semibold text-blue-950">Test scenarios</h2>
                  <p className="mt-2 text-sm text-blue-700">Load sample edge cases to test messy submissions, missing sections, and unusual references.</p>
                  <div className="mt-4 flex flex-wrap gap-3">
                    <button onClick={() => loadTestCase("messy")} className="rounded-2xl border border-blue-200 px-4 py-2 text-sm text-blue-800 hover:bg-blue-50">Load messy submission</button>
                    <button onClick={() => loadTestCase("missingSections")} className="rounded-2xl border border-blue-200 px-4 py-2 text-sm text-blue-800 hover:bg-blue-50">Load missing sections</button>
                    <button onClick={() => loadTestCase("unusualReferences")} className="rounded-2xl border border-blue-200 px-4 py-2 text-sm text-blue-800 hover:bg-blue-50">Load unusual references</button>
                  </div>
                </div>
              </div>

              <div className="space-y-6">
                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h2 className="text-xl font-semibold text-blue-950">Paste your work</h2>
                  <textarea value={inputText} onChange={(e) => setInputText(e.target.value)} className="mt-4 h-[360px] w-full rounded-2xl border border-blue-200 p-4 text-sm outline-none focus:border-blue-500" />
                </div>

                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h2 className="text-xl font-semibold text-blue-950">Choose style and convert</h2>
                  <div className="mt-4 grid gap-3 sm:grid-cols-2">
                    {Object.entries(styles).map(([key, value]) => {
                      const active = targetStyle === key;
                      return (
                        <button key={key} onClick={() => setTargetStyle(key)} className={`rounded-2xl border p-4 text-left transition ${active ? "border-blue-900 bg-blue-900 text-white shadow-md shadow-blue-900/20" : "border-blue-200 bg-white text-blue-950 hover:bg-blue-50"}`}>
                          <div className="text-base font-semibold">{value.name}</div>
                          <div className={`mt-1 text-sm ${active ? "text-blue-100" : "text-blue-700"}`}>{value.description}</div>
                        </button>
                      );
                    })}
                  </div>
                  <div className="mt-4 flex flex-wrap gap-3">
                    <button onClick={handleConvert} className="rounded-2xl bg-blue-900 px-5 py-3 text-sm font-medium text-white shadow-md shadow-blue-900/20">Convert document</button>
                    <button onClick={saveProjectHistory} className="rounded-2xl border border-blue-200 px-5 py-3 text-sm font-medium text-blue-800 hover:bg-blue-50">Save project</button>
                  </div>
                  <div className="mt-6 rounded-2xl border border-blue-100 bg-blue-50/40 p-4">
                    <div className="mb-2 text-sm font-semibold text-blue-950">Output preview</div>
                    <pre className="max-h-[430px] overflow-auto whitespace-pre-wrap text-sm text-blue-900">{outputText || "Your converted result will appear here."}</pre>
                  </div>
                </div>
              </div>
            </div>

            <div className="grid gap-6 lg:grid-cols-2">
              <div className="rounded-[30px] border border-amber-100 bg-white p-6 shadow-lg shadow-blue-100/30">
                <h3 className="text-lg font-semibold text-blue-950">Document checks</h3>
                <div className="mt-3 grid gap-3">
                  {warnings.length ? warnings.map((warning, index) => <div key={index} className="rounded-2xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900">{warning}</div>) : <div className="rounded-2xl border border-emerald-200 bg-emerald-50 p-4 text-sm text-emerald-900">No major formatting warnings found yet. Convert the document to run checks.</div>}
                </div>
              </div>
              <div className="rounded-[30px] border border-sky-100 bg-white p-6 shadow-lg shadow-blue-100/30">
                <h3 className="text-lg font-semibold text-blue-950">Smart structure insights</h3>
                <div className="mt-3 grid gap-3">
                  {smartInsights.length ? smartInsights.map((insight, index) => <div key={index} className="rounded-2xl border border-sky-200 bg-sky-50 p-4 text-sm text-sky-900">{insight}</div>) : <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4 text-sm text-blue-700">Turn on Smart assist and convert the document to get structure suggestions without generating new writing.</div>}
                </div>
              </div>
            </div>
          </div>
        )}

        {activeView === "dashboard" && (
          <div className="space-y-6">
            <div className="grid gap-4 md:grid-cols-3">
              {statCards.map((card) => (
                <div key={card.label} className="rounded-[28px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <div className="text-sm text-blue-700">{card.label}</div>
                  <div className="mt-2 text-3xl font-bold text-blue-950">{card.value}</div>
                </div>
              ))}
            </div>

            <div className="grid gap-6 lg:grid-cols-[1.1fr_0.9fr]">
              <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                <div className="mb-4 flex items-center justify-between">
                  <div>
                    <h2 className="text-xl font-semibold text-blue-950">Project history</h2>
                    <p className="text-sm text-blue-700">Saved conversions you can reopen anytime in this browser.</p>
                  </div>
                  <div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-blue-900 text-white">
                    <FolderOpen className="h-5 w-5" />
                  </div>
                </div>

                <div className="space-y-3">
                  {projectHistory.length ? projectHistory.map((entry) => (
                    <div key={entry.id} className={`rounded-2xl border p-4 ${selectedHistoryId === entry.id ? "border-blue-900 bg-blue-50" : "border-blue-100 bg-white"}`}>
                      <div className="flex flex-col gap-3 md:flex-row md:items-center md:justify-between">
                        <div>
                          <div className="font-semibold text-blue-950">{entry.title}</div>
                          <div className="mt-1 text-sm text-blue-700">{entry.targetStyle.toUpperCase()} · {entry.createdAt}</div>
                        </div>
                        <div className="flex gap-2">
                          <button onClick={() => loadHistoryItem(entry.id)} className="rounded-xl border border-blue-200 px-3 py-2 text-sm text-blue-800 hover:bg-blue-50">Open</button>
                          <button onClick={() => removeHistoryItem(entry.id)} className="rounded-xl border border-red-200 px-3 py-2 text-sm text-red-700 hover:bg-red-50">Delete</button>
                        </div>
                      </div>
                    </div>
                  )) : <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4 text-sm text-blue-700">No saved projects yet. Convert a draft and click “Save project”.</div>}
                </div>
              </div>

              <div className="space-y-6">
                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <div className="mb-4 flex items-center gap-3">
                    <div className="flex h-11 w-11 items-center justify-center rounded-2xl bg-blue-900 text-white">
                      {ownerMode || isSignedIn ? <UserCircle2 className="h-5 w-5" /> : <LogIn className="h-5 w-5" />}
                    </div>
                    <div>
                      <h3 className="text-lg font-semibold text-blue-950">Account</h3>
                      <p className="text-sm text-blue-700">Simple prototype account area</p>
                    </div>
                  </div>
                  <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4 text-sm text-blue-800">
                    {ownerMode
                      ? "Owner access is enabled on this prototype. Pro is unlocked on this browser."
                      : isSignedIn
                        ? "You are signed in as a normal user. Owner Pro access still requires the owner email and admin code."
                        : "Use the owner email and admin code below to unlock Pro owner access for yourself only."}
                  </div>
                  <div className="mt-4 grid gap-3">
                    <input
                      value={loginEmail}
                      onChange={(e) => setLoginEmail(e.target.value)}
                      placeholder="Owner email"
                      className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500"
                    />
                    <input
                      value={adminCode}
                      onChange={(e) => setAdminCode(e.target.value)}
                      placeholder="Admin code"
                      type="password"
                      className="rounded-2xl border border-blue-200 p-3 text-sm outline-none focus:border-blue-500"
                    />
                    <div className="rounded-2xl border border-blue-100 bg-white p-3 text-sm text-blue-700">
                      {accessMessage}
                    </div>
                  </div>
                  <div className="mt-4 flex flex-wrap gap-3">
                    <button
                      onClick={enableOwnerAccess}
                      className="rounded-2xl bg-blue-900 px-4 py-3 text-sm font-medium text-white"
                    >
                      Unlock owner Pro
                    </button>
                    <button
                      onClick={disableOwnerAccess}
                      className="rounded-2xl border border-blue-200 px-4 py-3 text-sm font-medium text-blue-800 hover:bg-blue-50"
                    >
                      Disable owner access
                    </button>
                    <button
                      onClick={() => setIsSignedIn((prev) => !prev)}
                      className="rounded-2xl border border-blue-200 px-4 py-3 text-sm font-medium text-blue-800 hover:bg-blue-50"
                    >
                      {isSignedIn ? "Sign out" : "Sign in normally"}
                    </button>
                  </div>
                </div>

                <div className="rounded-[30px] border border-blue-100 bg-white p-6 shadow-lg shadow-blue-100/40">
                  <h3 className="text-lg font-semibold text-blue-950">Selected project</h3>
                  {selectedHistory ? (
                    <div className="mt-4 space-y-3 text-sm text-blue-800">
                      <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4"><span className="font-semibold">Title:</span> {selectedHistory.title}</div>
                      <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4"><span className="font-semibold">Format:</span> {selectedHistory.targetStyle}</div>
                      <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4"><span className="font-semibold">Saved:</span> {selectedHistory.createdAt}</div>
                    </div>
                  ) : (
                    <div className="mt-4 rounded-2xl border border-blue-100 bg-blue-50/40 p-4 text-sm text-blue-700">Choose a saved project to preview its details here.</div>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}

        {activeView === "pricing" && (
          <div className="space-y-6">
            <div className="rounded-[30px] border border-blue-100 bg-white p-8 shadow-lg shadow-blue-100/40">
              <div className="max-w-2xl">
                <div className="mb-3 inline-flex items-center gap-2 rounded-full bg-blue-100 px-3 py-1 text-sm text-blue-800">
                  <CreditCard className="h-4 w-4" />
                  Pricing mockup for a future launch
                </div>
                <h2 className="text-3xl font-bold text-blue-950">Simple student-friendly pricing</h2>
                <p className="mt-3 text-blue-700">This screen gives the product a more realistic SaaS structure. Owner access now requires the owner email and admin code instead of a visible toggle.</p>
              </div>
            </div>

            <div className="grid gap-6 md:grid-cols-2">
              {plans.map((pricingPlan) => (
                <div key={pricingPlan.key} className={`rounded-[30px] border p-6 shadow-lg ${effectivePlan === pricingPlan.key ? "border-blue-900 bg-blue-900 text-white shadow-blue-900/20" : "border-blue-100 bg-white text-blue-950 shadow-blue-100/40"}`}>
                  <div className="flex items-center justify-between">
                    <div>
                      <h3 className="text-2xl font-bold">{pricingPlan.name}</h3>
                      <p className={`mt-1 text-sm ${plan === pricingPlan.key ? "text-blue-100" : "text-blue-700"}`}>{pricingPlan.tagline}</p>
                    </div>
                    <ShieldCheck className="h-6 w-6" />
                  </div>
                  <div className="mt-6 text-4xl font-bold">{pricingPlan.price}</div>
                  <div className="mt-6 space-y-3">
                    {pricingPlan.features.map((feature) => (
                      <div key={feature} className={`flex items-center gap-3 rounded-2xl border p-3 ${plan === pricingPlan.key ? "border-blue-700 bg-blue-800/30" : "border-blue-100 bg-blue-50/40"}`}>
                        <CheckCircle2 className="h-4 w-4" />
                        <span className="text-sm">{feature}</span>
                      </div>
                    ))}
                  </div>
                  <button
                    onClick={() => {
                      if (ownerMode) return;
                      setPlan(pricingPlan.key);
                    }}
                    className={`mt-6 w-full rounded-2xl px-4 py-3 text-sm font-medium ${effectivePlan === pricingPlan.key ? "bg-white text-blue-900" : "bg-blue-900 text-white"}`}
                  >
                    {ownerMode && pricingPlan.key === "pro" ? "Owner unlocked" : effectivePlan === pricingPlan.key ? "Current plan" : "Select plan"}
                  </button>
                </div>
              ))}
            </div>
          </div>
        )}
              <footer className="mt-12 border-t border-blue-100 pt-6 text-center text-sm text-gray-500">
  Powered by{" "}
  <a
    href="https://www.tiktok.com/@som_snult"
    target="_blank"
    rel="noopener noreferrer"
    className="font-semibold text-blue-700 hover:underline"
  >
    Onajobi Sultan
  </a>
  <div className="mt-2 text-xs text-gray-400">© {new Date().getFullYear()} FormatPaper</div>
</footer>
      </div>
    </div>
  );
}
