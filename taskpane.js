// ============================================================================
// CONFIGURATION ET ÉTAT GLOBAL
// ============================================================================

let JIRA_BASE_URL = "";
let JIRA_COLUMN = "A";
let JIRA_PROJECTS_SHEET = "";
let PLANNING_SHEET = "";
const STATUS_CONTAINER_ID = "weekPlanning";
const JIRA_TITLE_ID = "jira-title";
const JIRA_LINKS_CONTAINER_ID = "links-container";

let jiraPrefixes = [];
let jiraRegex = null;
let refreshInProgress = false;
let pendingSelection = null;
let selectionGeneration = 0;

// ============================================================================
// GESTION RÉACTIVE DE LA SÉLECTION
// Seule la sélection la plus récente est traitée. Les résultats obsolètes sont
// abandonnés après context.sync() afin d'éviter les rendus inutiles.
// ============================================================================

function scheduleSelectionRefresh(event) {
  // Effacer les messages produits par les boutons de copie lors d'un changement de cellule.
  const commentsContainer = document.getElementById(STATUS_CONTAINER_ID);
  if (commentsContainer) commentsContainer.textContent = "";

  selectionGeneration += 1;
  pendingSelection = event && event.address
    ? { address: event.address, worksheetId: event.worksheetId || null, generation: selectionGeneration }
    : { address: null, worksheetId: null, generation: selectionGeneration };

  if (!refreshInProgress) {
    refreshLatestSelection();
  }
}

async function refreshLatestSelection() {
  refreshInProgress = true;
  try {
    while (pendingSelection) {
      const selection = pendingSelection;
      pendingSelection = null;
      await handleSelectionChange(selection);
    }
  } finally {
    refreshInProgress = false;
    if (pendingSelection) {
      refreshLatestSelection();
    }
  }
}

// Fonction principale pour l'initialisation du complément
// ============================================================================
// INITIALISATION DU COMPLÉMENT
// ============================================================================

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    handleAddInInitialization();
    configureAutoOpen();
  }
});

async function handleAddInInitialization() {
  try {
    await Excel.run(async (context) => {
      await loadConfiguration(context);
      jiraPrefixes = await loadJiraPrefixesFromExcel(context);
      const escapedPrefixes = jiraPrefixes.map((prefix) => prefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"));
      jiraRegex = escapedPrefixes.length > 0
        ? new RegExp(`(?<![A-Za-z0-9])(${escapedPrefixes.join("|")})\\d+`, "gi")
        : null;

      context.workbook.onSelectionChanged.add(scheduleSelectionRefresh);
      await context.sync();
    });

    // Premier rafraîchissement seulement après la fin du Excel.run d'initialisation.
    scheduleSelectionRefresh();
  } catch (error) {
    console.error("Erreur lors de l'initialisation du complément : ", error);
  }
}

// ============================================================================
// CONFIGURATION JIRA
// ============================================================================

async function loadJiraPrefixesFromExcel(context) {
  const prefixes = new Set();
  try {
    const jiraProjetSheet = context.workbook.worksheets.getItem(JIRA_PROJECTS_SHEET);
    const usedRange = jiraProjetSheet.getUsedRange();
    const columnARange = jiraProjetSheet.getRange(`${JIRA_COLUMN}:${JIRA_COLUMN}`).getUsedRange(); // Obtenir la première colonne du range utilisé (colonne A)

    columnARange.load("values");
    await context.sync();

    columnARange.values.forEach((row) => {
      if (typeof row[0] === "string" && row[0].trim().endsWith("-")) {
        prefixes.add(row[0].trim());
      }
    });
  } catch (error) {
    console.error("Erreur lors du chargement des préfixes Jira depuis la colonne A : ", error.message);
  }
  return Array.from(prefixes);
}

// ============================================================================
// ANALYSE DE LA SÉLECTION ET AFFICHAGE DES LIENS JIRA
// Une seule passe compte les lignes, détecte Jira, extrait le texte et l'emoji.
// ============================================================================

async function handleSelectionChange(selection) {
  try {
    await Excel.run(async (context) => {
      const range = selection.address
        ? (selection.worksheetId
          ? context.workbook.worksheets.getItem(selection.worksheetId).getRange(selection.address)
          : context.workbook.worksheets.getActiveWorksheet().getRange(selection.address))
        : context.workbook.getSelectedRange();

      range.load("text");
      await context.sync();

      // Ne pas analyser ni afficher une sélection devenue obsolète pendant context.sync().
      if (selection.generation !== selectionGeneration) return;

      const uniqueLinks = new Map();
      let lineCount = 0;

      // Une seule passe : comptage des tâches, extraction Jira, texte et emoji.
      for (const row of range.text) {
        for (const rawCellText of row) {
          const cellText = String(rawCellText || "").replace(/\r\n?/g, "\n");
          if (cellText === "") continue;

          const lines = cellText.split("\n");
          lineCount += lines.length;
          if (!jiraRegex) continue;

          for (const line of lines) {
            jiraRegex.lastIndex = 0;
            let match;
            while ((match = jiraRegex.exec(line)) !== null) {
              const issueKey = match[0].toUpperCase();
              if (uniqueLinks.has(issueKey)) continue;

              let taskText = line.substring(match.index + match[0].length)
                .replace(/^[\s:;,\-|–—]+/, "").trim();
              const emojiMatch = taskText.match(/((?:\p{Extended_Pictographic}|\p{Emoji_Presentation}|\uFE0F|\u200D)+)\s*$/u);
              const emoji = emojiMatch ? emojiMatch[1] : "";
              if (emoji) taskText = taskText.substring(0, taskText.length - emojiMatch[0].length).trim();

              uniqueLinks.set(issueKey, {
                name: issueKey,
                url: `${JIRA_BASE_URL}${issueKey}`,
                text: taskText,
                emoji: emoji
              });
            }
          }
        }
      }

      if (selection.generation === selectionGeneration) {
        const sortedLinks = Array.from(uniqueLinks.values()).sort(compareJiraLinks);
        displayHyperlinks(sortedLinks, lineCount);
      }
    });
  } catch (error) {
    const message = String(error && error.message ? error.message : error);
    const code = error && error.code ? error.code : "";
    const isCellEditMode =
      code === "InvalidOperationInCellEditMode" ||
      message.includes("CellEditMode") ||
      message.includes("cell edit mode");

    if (isCellEditMode) return;
    console.error(error);
  }
}

let lastJiraRenderKey = "";

function displayHyperlinks(links, lineCount) {
  const renderKey = `${lineCount}|${links.map((link) => `${link.name}|${link.text}|${link.emoji}`).join(";")}`;
  if (renderKey === lastJiraRenderKey) return;
  lastJiraRenderKey = renderKey;

  const title = document.getElementById(JIRA_TITLE_ID);
  const container = document.getElementById(JIRA_LINKS_CONTAINER_ID);
  title.textContent = `Liens Jira (${links.length} / ${lineCount} tâche${lineCount > 1 ? "s" : ""})`;
  container.innerHTML = "";
  const fragment = document.createDocumentFragment();

  links.forEach((link) => {
    const line = document.createElement("div");
    const a = document.createElement("a");
    a.href = link.url;
    a.textContent = link.name;
    a.target = "_blank";
    a.rel = "noopener noreferrer";
    if (link.text) {
      // Afficher le texte de la tâche dans une info-bulle au survol du lien.
      a.title = link.text;
      a.setAttribute("aria-label", `${link.name} - ${link.text}`);
    }
    line.appendChild(a);

    if (link.emoji) {
      const emoji = document.createElement("span");
      emoji.textContent = ` ${link.emoji}`;
      emoji.setAttribute("aria-hidden", "true");
      line.appendChild(emoji);
    }

    fragment.appendChild(line);
  });
  container.appendChild(fragment);
}

function compareJiraLinks(linkA, linkB) {
  return linkA.name.localeCompare(linkB.name, "fr", {
    numeric: true,
    sensitivity: "base"
  });
}

// ============================================================================
// GESTION DU PLANNING
// ============================================================================

async function addNewWeek() {
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const usedRange = sheet.getUsedRange();
      usedRange.load(["rowCount", "values"]);
      await context.sync();

      const stafNb = findStafNumber(usedRange);
      const oldWeek = 3 + stafNb;
      // Insérer des nouvelles ligne en début de fichier
      sheet.getRange(`${1}:${oldWeek}`).insert(Excel.InsertShiftDirection.down);

      // Copier la semaine précédente dans les cellule insérées
      const sourceRange = sheet.getRangeByIndexes(oldWeek, 0, stafNb + 3, 6);
      const targetRange = sheet.getRangeByIndexes(0, 0, stafNb + 3, 6);
      targetRange.copyFrom(sourceRange, Excel.RangeCopyType.all);

      // Vider la nouvelle semaine
      const targetRange2 = sheet.getRangeByIndexes(2, 1, stafNb + 2 - 2, 6 - 1);
      targetRange2.clear(Excel.ClearApplyTo.contents);

      await context.sync();
    });
  } catch (error) {
    console.error(error);
  }
}

function findStafNumber(sheetContent) {
  const x = 3;
  let firstNonEmptyRow = x;
  for (let i = x; i <= sheetContent.rowCount; i++) {
    if (sheetContent.values[i - 1][0] == "") {
      firstNonEmptyRow = i;
      break;
    }
  }
  return firstNonEmptyRow - x;
}
// ============================================================================
// EXTRACTION DES TÂCHES NON TERMINÉES
// Une tâche est terminée uniquement lorsque sa ligne se termine par ✅.
// ============================================================================

async function extractSelectedLinesWithoutEmoji() {
  try {
    await Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      range.load("text");
      await context.sync();

      const unfinishedLines = [];
      const uniqueUnfinishedLines = new Set();
      // Une tâche est considérée terminée uniquement si sa ligne finit par ✅.
      // Les autres emojis éventuels ne sont pas utilisés comme statut de fin.
      const completedTaskRegex = /✅\uFE0F?\s*$/u;

      range.text.forEach((row) => row.forEach((cellText) => {
        String(cellText || "")
          .replace(/\r\n/g, "\n")
          .replace(/\r/g, "\n")
          .split("\n")
          .forEach((line) => {
            // Conserver le contenu original, sans nettoyage.
            if (line.trim() !== "" && !completedTaskRegex.test(line)) {
              // Dédupliquer sans tenir compte des espaces de début/fin ni de la casse.
              const duplicateKey = line.trim().toLocaleLowerCase("fr");
              if (!uniqueUnfinishedLines.has(duplicateKey)) {
                uniqueUnfinishedLines.add(duplicateKey);
                unfinishedLines.push(line);
              }
            }
          });
      }));
      await copySelectedLinesWithoutEmojiToClipboard(unfinishedLines);
    });
  } catch (error) {
    const message = String(error && error.message ? error.message : error);
    const code = error && error.code ? error.code : "";
    const isCellEditMode =
      code === "InvalidOperationInCellEditMode" ||
      message.includes("CellEditMode") ||
      message.includes("cell edit mode");

    if (isCellEditMode) return;
    console.error(error);
  }
}

// ============================================================================
// PRESSE-PAPIERS
// L'API moderne est tentée en premier, avec repli vers execCommand pour les
// restrictions de Permissions Policy rencontrées dans Script Lab.
// ============================================================================

async function copyTextToClipboard(text) {
  function copyWithExecCommand(value) {
    const textarea = document.createElement("textarea");
    textarea.value = value;
    textarea.setAttribute("readonly", "");
    textarea.style.position = "fixed";
    textarea.style.top = "0";
    textarea.style.left = "0";
    textarea.style.width = "1px";
    textarea.style.height = "1px";
    textarea.style.opacity = "0";
    document.body.appendChild(textarea);
    textarea.focus();
    textarea.select();
    textarea.setSelectionRange(0, textarea.value.length);
    let copied = false;
    try {
      copied = document.execCommand("copy");
    } finally {
      document.body.removeChild(textarea);
    }
    return copied;
  }

  if (navigator.clipboard && window.isSecureContext) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch (clipboardError) {
      return copyWithExecCommand(text);
    }
  }
  return copyWithExecCommand(text);
}

function copyHtmlToClipboard(html) {
  const copyContainer = document.createElement("div");
  copyContainer.innerHTML = html;
  copyContainer.setAttribute("contenteditable", "true");
  copyContainer.style.position = "fixed";
  copyContainer.style.left = "-9999px";
  copyContainer.style.top = "0";
  document.body.appendChild(copyContainer);

  const selection = window.getSelection();
  const range = document.createRange();
  range.selectNodeContents(copyContainer);
  selection.removeAllRanges();
  selection.addRange(range);

  let copied = false;
  try {
    copied = document.execCommand("copy");
  } finally {
    selection.removeAllRanges();
    document.body.removeChild(copyContainer);
  }
  return copied;
}

async function copySelectedLinesWithoutEmojiToClipboard(lines) {
  const textToCopy = lines.join("\r\n");
  const container = document.getElementById(STATUS_CONTAINER_ID);
  container.innerHTML = "";

  if (lines.length === 0) {
    container.textContent = "Toutes les tâches sélectionnées sont terminées.";
    return;
  }

  const copied = await copyTextToClipboard(textToCopy);

  if (copied) {
    container.textContent = `${lines.length} tâche${lines.length > 1 ? "s" : ""} non cloturée${lines.length > 1 ? "s" : ""} copiée${lines.length > 1 ? "s" : ""} dans le presse-papiers.`;
  } else {
    container.textContent = "La copie automatique est bloquée par Script Lab.";
  }
}

function extactWeekN(context) {
  extactWeek(context, "n");
}

function extactWeekN_1(context) {
  extactWeek(context, "n-1");
}

// ============================================================================
// EXTRACTIONS HEBDOMADAIRES
// ============================================================================

async function extactWeek(context, week) {
  await Excel.run(async (context) => {
    let selectedSheet = context.workbook.worksheets.getItem(PLANNING_SHEET); //getActiveWorksheet();

    // Set range G18:H18 on selectedSheet
    let currentDate = new Date();
    let previusWeek = new Date(currentDate);
    previusWeek.setDate(currentDate.getDate() - 7);
    let targetDate;
    switch (week) {
      case "n":
        targetDate = currentDate;
        break;

      case "n-1":
        targetDate = previusWeek;
        break;
    }

    const weeknumber = getISOWeekNumber(targetDate);
    let targetWeek = "SEMAINE " + weeknumber;
    const usedRange = selectedSheet.getUsedRange();
    //usedRange.load('rowCount');
    usedRange.load(["rowCount", "columnCount", "values"]);
    await context.sync();

    const rowCount = usedRange.rowCount;
    let lineOffPlanning = 0;
    const values = usedRange.values;

    for (let i = 0; i < rowCount; i++) {
      if (usedRange.values[i][1] == targetWeek) {
        lineOffPlanning = i + 2;
        break;
      }
    }

    let endOfWeek = lineOffPlanning + findStafNumber(usedRange);
    let text = "";
    for (let l = lineOffPlanning; l < endOfWeek; l++) {
      for (let c = 0; c < 6; c++) {
        if (usedRange.values[l][c] != "") {
          c == 0 ? (text = text + "<h2>") : (text = text + "\n");
          text = text + usedRange.values[l][c];
          c == 0 ? (text = text + "</h2>") : (text = text + "\n");
        }
      }
      text = text + "</li></ul>";
    }

    text = formatingText(text);
    let jiraLinks;
    jiraLinks = addJiraLinks(text);

    for (let j = jiraLinks.length - 1; j >= 0; j--) {
      text =
        text.substring(0, jiraLinks[j].index) +
        jiraLinks[j].href +
        text.substring(jiraLinks[j].index + jiraLinks[j].name.length);
    }
    // Copier directement le HTML généré par l'ancienne extraction afin de
    // conserver exactement les titres, listes, retours à la ligne et liens Jira.
    const label = week === "n" ? "courante" : "précédente";
    const copied = copyHtmlToClipboard(text);
    const container = document.getElementById(STATUS_CONTAINER_ID);
    container.textContent = copied
      ? `Semaine ${label} copiée dans le presse-papiers.`
      : `Impossible de copier la semaine ${label}.`;
  });
}

// ============================================================================
// MISE EN FORME ET UTILITAIRES
// ============================================================================

function formatingText(value) {
  let modifiedValue = value;
  modifiedValue = replaceRecursive(modifiedValue, "\n", "<br>");
  modifiedValue = replaceRecursive(modifiedValue, "# ", "");
  modifiedValue = replaceRecursive(modifiedValue, "#", "");
  modifiedValue = replaceRecursive(modifiedValue, "<br><br>", "<br>");
  modifiedValue = replaceRecursive(modifiedValue, "</h2><br>", "</h2><ul><li>");
  modifiedValue = replaceRecursive(modifiedValue, "<br><h2>", "</li></ul><h2>");
  modifiedValue = replaceRecursive(modifiedValue, "<br></li></ul>", "</li></ul>");
  modifiedValue = replaceRecursive(modifiedValue, "<br>", "</li><li>");
  return modifiedValue;
  //return value
}

function replaceRecursive(texte, recherche, remplacement) {
  // Recherche toutes les occurrences de 'recherche' dans 'texte'
  let index = texte.indexOf(recherche);

  // Base de la récursion : si aucune occurrence n'est trouvée, retourne le texte tel quel
  if (index === -1) return texte;

  // Remplace l'occurrence actuelle et appelle récursivement pour le reste du texte
  let nouveauTexte = texte.substring(0, index) + remplacement + texte.substring(index + recherche.length);

  return replaceRecursive(nouveauTexte, recherche, remplacement);
}

function addJiraLinks(text) {
  let links = [];
  let newValue = text;
  const regexPattern = `(${jiraPrefixes.join("|")})\\d+`;
  const regex = new RegExp(regexPattern, "gi");

  let match;
  let indexMatch;
  while ((match = regex.exec(newValue)) !== null) {
    let issueKey = match[0];
    if (match) {
      indexMatch = match.index;
    }
    let issueKeyURL = "<a href='" + JIRA_BASE_URL + issueKey + "'>" + issueKey + "</a>";
    links.push({ index: indexMatch, name: issueKey, href: issueKeyURL });
  }
  return links;
}

function getISOWeekNumber(date) {
  const temp = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = temp.getUTCDay() || 7;
  temp.setUTCDate(temp.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(temp.getUTCFullYear(), 0, 1));
  return Math.ceil(((temp - yearStart) / 86400000 + 1) / 7);
}

async function loadConfiguration(context) {
  const keys = ["CFG_JIRA_URL", "CFG_JIRA_SHEET", "CFG_JIRA_COLUMN", "CFG_PLANNING_SHEET"];
  const ranges = keys.map(k => context.workbook.names.getItem(k).getRange());
  ranges.forEach(r => r.load("values"));
  await context.sync();
  const values = ranges.map(r => String(r.values[0][0] || "").trim());
  if (values.some(v => !v)) throw new Error("Configuration du classeur incomplete");
  [JIRA_BASE_URL, JIRA_PROJECTS_SHEET, JIRA_COLUMN, PLANNING_SHEET] = values;
  if (!/^[A-Z]{1,3}$/i.test(JIRA_COLUMN)) throw new Error("Colonne de configuration invalide");
  if (!/^https:\/\//i.test(JIRA_BASE_URL)) throw new Error("URL de configuration invalide");
}

async function configureAutoOpen() {
  const tag = "[PAC autoopen]";

  try {
    if (Office.addin?.setStartupBehavior) {
      await Office.addin.setStartupBehavior(
        Office.StartupBehavior.load
      );
      console.info(tag, "Démarrage automatique configuré");

      const behavior = await Office.addin.getStartupBehavior();
      console.info(tag, "Comportement actuel :", behavior);
    } else {
      console.warn(tag, "API de démarrage indisponible");
    }

    const settings = Office.context.document.settings;

    settings.set("Office.AutoShowTaskpaneWithDocument", true);

    settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        console.info(tag, "Paramètre enregistré avec succès");
      } else {
        console.error(tag, "Échec de l'enregistrement", result.error);
      }
    });
    
    // Demander l'ouverture automatique du panneau latéral
    try {
      await Office.addin.showAsTaskpane();
      console.info("[PAC autoopen] Panneau latéral demandé");
    } catch (error) {
      console.error("[PAC autoopen] Impossible d'ouvrir le panneau :", error);
    }
  } catch (error) {
    console.error(tag, "Erreur de configuration", error);
  }
}
