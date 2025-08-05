import { CONFIG } from './config.js';

let shouldStop = false;

const COLUMN_NAMES = CONFIG.COLUMN_NAMES;

Office.onReady(() => {
  document.getElementById("processBtn").onclick = startProcess;
  document.getElementById("stopBtn").onclick = () => {
    shouldStop = true;
    showProgress("⏹️ Przerywanie procesu...");
  };
});

async function startProcess() {
  shouldStop = false;
  document.getElementById("processBtn").disabled = true;
  document.getElementById("processBtn").style.opacity = "0.5";
  document.getElementById("processBtn").style.pointerEvents = "none";
  document.getElementById("stopBtn").style.display = "inline-block";
  document.getElementById("progressBarContainer").style.display = "block";
  clearError();

  try {
    // Załaduj cennik
    showProgress("Ładuję cennik...");
    const cennik = await loadPricelist();
    if (!cennik || cennik.length === 0) {
      throw new Error("Cennik jest pusty lub nie został poprawnie załadowany.");
    }

    //Załaduj dane z Excela
    showProgress("Pobieram dane z Excela...");
    if (!cennik || cennik.length === 0) {
      throw new Error("Plik wyceny jest pusty lub nie został poprawnie załadowany.");
    }

    const { headers, dataRows } = await getSheetDataWithHeaders();
    const colIndexes = findColumnIndexes(headers);

    // Sprawdź wymagane kolumny wejściowe i wynikowe
    const required = ["kategorie_instalacji", "filtr_asortymentu", "opis", "producent", "typ", "jednostka_miary"];
    const outputs = ["kod_budzetowy", "cena_materialu", "cena_robocizny"];

    for (const key of required) {
      if (colIndexes[key] === undefined)
        throw new Error("Brak kolumny źródłowej: " + key + " w nagłówkach!");
    }
    for (const key of outputs) {
      if (colIndexes[key] === undefined)
        throw new Error("Brak kolumny wynikowej: " + key + " w nagłówkach!");
    }

    // Sprawdz ilość pozycji do przetworzenia
    if (dataRows.length === 0) throw new Error("Brak pozycji do wyceny w arkuszu");
    const totalRows = dataRows.length;
    const rowsToProcess = [];

    // Wypełnianie danych
    for (let i = 0; i < totalRows; i++) {
      if (shouldStop) break;

      updateProgressBar(i + 1, totalRows, `Pozycja ${i + 1} z ${totalRows}...`);
      const row = dataRows[i];

      // Pomijaj wiersze bez filtra asortymentu
      if (!row[colIndexes.filtr_asortymentu] || String(row[colIndexes.filtr_asortymentu]).trim() === "") {
        continue;
      }

      // Sprawdź co trzeba uzupełnić
      const currentKod = row[colIndexes.kod_budzetowy];
      const currentCenaMaterialu = row[colIndexes.cena_materialu];
      const currentCenaRobocizny = row[colIndexes.cena_robocizny];

      const needsKod = !currentKod || String(currentKod).trim() === "";
      const needsMaterial = !currentCenaMaterialu || currentCenaMaterialu === 0;
      const needsRobocizna = !currentCenaRobocizny || currentCenaRobocizny === 0;

      // Jeśli wszystko jest już uzupełnione, pomiń
      if (!needsKod && !needsMaterial && !needsRobocizna) {
        continue;
      }

      const item = {
        kategorie_instalacji: row[colIndexes.kategorie_instalacji],
        filtr_asortymentu: row[colIndexes.filtr_asortymentu],
        opis: row[colIndexes.opis],
        producent: row[colIndexes.producent],
        typ: row[colIndexes.typ],
        jednostka_miary: row[colIndexes.jednostka_miary]
      };

      // Przefiltruj cennik po asortymencie i kategoriach instalacji
      const filteredCennik = filterPricelistByCategory(cennik, item.filtr_asortymentu, item.kategorie_instalacji);

      // Jeśli nie ma pozycji w cenniku, pomiń
      if (filteredCennik.length === 0) {
        row[colIndexes.komentarz_ai] = "Nie wysłano do AI - Brak pozycji w cenniku dla tego asortymentu i kategorii instalacji";
        row[colIndexes.dane_ai_wyslane] = JSON.stringify(item);
        row[colIndexes.dane_ai_otrzymane] = "";
        continue;
      }

      // Zapytaj AI o wycenę
      const aiRes = await queryAI(item, filteredCennik);

      if (aiRes.cena_materialu && aiRes.cena_robocizny && aiRes.kod_budzetowy) {
        
        // Aktualizuj kolumny wynikowe w Excelu
        await Excel.run(async (context) => {
          const sheet = context.workbook.worksheets.getActiveWorksheet();
          const rowNum = i + 1; // dataRows startuje od 0, ale +1 bo nagłówki są w 0
          // Każda kolumna po kolei:
          if (needsKod) sheet.getCell(rowNum, colIndexes.kod_budzetowy).values = aiRes.kod_budzetowy;
          if (needsMaterial) sheet.getCell(rowNum, colIndexes.cena_materialu).values = aiRes.cena_materialu;
          if (needsRobocizna) sheet.getCell(rowNum, colIndexes.cena_robocizny).values = aiRes.cena_robocizny;
          sheet.getCell(rowNum, colIndexes.dane_ai_wyslane).values = JSON.stringify(item);
          sheet.getCell(rowNum, colIndexes.dane_ai_otrzymane).values = JSON.stringify(aiRes);
          sheet.getCell(rowNum, colIndexes.komentarz_ai).values = aiRes.komentarz;
          await context.sync();
        });
      }
      await new Promise(resolve => setTimeout(resolve, 100));
    }

    updateProgressBar(totalRows, totalRows, shouldStop ? "⏹️ Proces zatrzymany. Częściowe dane zapisane!" : "✅ Gotowe! Dane wpisane do arkusza.");

  } catch (err) {
    showError(err.message);
  } finally {
    document.getElementById("processBtn").disabled = false;
    document.getElementById("processBtn").style.opacity = "1";
    document.getElementById("processBtn").style.pointerEvents = "auto";
    document.getElementById("stopBtn").style.display = "none";
  }
}

// Automatyczne znajdowanie indeksów kolumn na podstawie nagłówków
function findColumnIndexes(headers) {
  const indexes = {};
  for (const key in COLUMN_NAMES) {
    for (const possible of COLUMN_NAMES[key]) {
      const idx = headers.findIndex(h => ("" + h).trim().toLowerCase() === possible.toLowerCase());
      if (idx !== -1) {
        indexes[key] = idx;
        break;
      }
    }
  }
  return indexes;
}

// Pobieranie nagłówków i danych
async function getSheetDataWithHeaders() {
  return await Excel.run(async (context) => {
    const sheet = context.workbook.worksheets.getActiveWorksheet();
    const usedRange = sheet.getUsedRange();
    usedRange.load("values");
    await context.sync();
    const rows = usedRange.values;
    if (rows.length < 2) throw new Error("Brak pozycji do wyceny w arkuszu");
    const headers = [...rows[1]];
    const dataRows = rows.slice(1).map(r => {
      while (r.length < headers.length) r.push("");
      return r;
    });
    return { headers, dataRows };
  });
}

// Progress bar & komunikaty
function updateProgressBar(current, total, txt = "") {
  const perc = Math.round((current / total) * 100);
  document.getElementById("progressFill").style.width = perc + "%";
  document.getElementById("progressText").innerText = txt + ` [${perc}%]`;
}
function showProgress(msg) {
  document.getElementById("progressText").innerText = msg;
  document.getElementById("progressBarContainer").style.display = "block";
}
function showError(msg) {
  document.getElementById("errorContainer").innerText = msg;
}
function clearError() {
  document.getElementById("errorContainer").innerText = "";
}

// Ładowanie cennika
async function loadPricelist() {

  try {

    // Pobierz plik cennika z assets
    const response = await fetch('assets/cennik.xlsx');
    const arrayBuffer = await response.arrayBuffer();

    const workbook = XLSX.read(arrayBuffer, { type: 'array' });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];

    const jsonData = XLSX.utils.sheet_to_json(worksheet);
    return jsonData;
  } catch (error) {
    console.error("Error loading pricelist:", error);
    return [];
  }
}

// Filtrowanie cennika po asortymencie i kategoriach instalacji
function filterPricelistByCategory(pricelist, filterCategory, categoryInstallations) {
  // Najpierw filtruj po asortymencie
  let filtered = pricelist;
  if (filterCategory) {
    filtered = filtered.filter(item =>
      String(item["Filtr asortymentu"] || "").toLowerCase().includes(filterCategory.toLowerCase())
    );
  }

  // Następnie filtruj po kategoriach instalacji (jeśli podano)
  if (categoryInstallations && categoryInstallations.trim() !== "") {
    // Rozdziel wartości po przecinku i spacji, usuń puste
    const categories = categoryInstallations.split(/[.,]\s*/).map(c => c.trim()).filter(Boolean);

    // Sprawdź, czy w cenniku są niepuste kategorie instalacji
    const hasNonEmptyCategory = filtered.some(item => item["Kategorie instalacji"] && String(item["Kategorie instalacji"]).trim() !== "");

    if (hasNonEmptyCategory) {
      filtered = filtered.filter(item => {
        const itemCategories = String(item["Kategorie instalacji"] || "").toLowerCase();
        // Dopasuj jeśli którakolwiek z kategorii występuje w polu
        return categories.some(cat => itemCategories.includes(cat.toLowerCase()));
      });
    }
  }

  return filtered;
}

// Zapytanie do AI
async function queryAI(itemData, filteredPricelist) {

  const prompt_user = `
Jesteś asystentem do analizy cennika HVAC. Przeanalizuj szukaną pozycję (parametry techniczne). 
Znajdź w cenniku jedną pozycję spełniającą wymagania (specyfikacja techniczna, jednostka miary, producent).
Format odpowiedzi: {"cena_materialu": liczba, "cena_robocizny": liczba, "kod_budzetowy": "wartości", "komentarz": "krótkie wyjaśnienie wyboru pozycji z cennika"}.
Kody budżetowe bierz tylko z kolumny "Kod budżetowy" w cenniku. 
Nie dodawaj komentarzy poza JSON. Używaj tylko danych z cennika.
Jeśli brak dopasowania zwróć 0 i pusty string.
SZUKANA POZYCJA: Opis: "${itemData.opis}", Producent: "${itemData.producent}", Typ: "${itemData.typ}"
CENNIK: ${JSON.stringify(filteredPricelist)}`;

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 30000);

  try {
    const resp = await fetch(`${CONFIG.API_URL}`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Authorization": `Bearer ${CONFIG.API_KEY}`,
      },
      body: JSON.stringify({
        model: CONFIG.AI_MODEL,
        messages: [{ role: "user", content: prompt_user }],
        temperature: 0.1
      }),
      signal: controller.signal
    });

    clearTimeout(timeout);
    const data = await resp.json();
    const content = data.choices[0].message.content;
    const jsonMatch = content.match(/\{[\s\S]*\}/);

    if (jsonMatch) {
      const result = JSON.parse(jsonMatch[0]);
      return {
        cena_materialu: parseFloat(result.cena_materialu),
        cena_robocizny: parseFloat(result.cena_robocizny),
        kod_budzetowy: result.kod_budzetowy,
        komentarz: result.komentarz
      };
    }
  } catch (e) { console.error("queryAI error:", e); }
}

// Funkcja do pobrania tokenu dostępu
async function getAccessToken(tenantUrl, tenantId, clientId, clientSecret) {
  const url = `https://accounts.accesscontrol.windows.net/${tenantId}/tokens/OAuth/2`;

  const params = new URLSearchParams();
  params.append('grant_type', 'client_credentials');
  params.append('client_id', `${clientId}@${tenantId}`);
  params.append('client_secret', clientSecret);
  params.append('resource', `${tenantUrl}@${tenantId}`);

  const response = await fetch(url, {
    method: 'POST',
    body: params
  });

  const data = await response.json();
  return data.access_token;
}

// Funkcja do pobrania pliku cennika z SharePoint
async function downloadFileFromSharePoint(siteUrl, filePath, accessToken) {
  const url = `${siteUrl}/_api/web/GetFileByServerRelativeUrl('${filePath}')/$value`;

  const response = await fetch(url, {
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Accept': 'application/octet-stream'
    }
  });

  if (!response.ok) {
    throw new Error(`Failed to download file: ${response.statusText}`);
  }

  return await response.arrayBuffer();
}

// Funkcja do pobrania cennika z SharePoint

async function loadPricelistFromSharePoint() {
  const tenantUrl = CONFIG.TENANT_URL;
  const tenantId = CONFIG.TENANT_ID;
  const clientId = CONFIG.CLIENT_ID;
  const clientSecret = CONFIG.CLIENT_SECRET;
  const siteUrl = CONFIG.SITE_URL;
  const filePath = CONFIG.FILE_PATH;

  try {
    const token = await getAccessToken(tenantUrl, tenantId, clientId, clientSecret);
    const arrayBuffer = await downloadFileFromSharePoint(siteUrl, filePath, token);

    const workbook = XLSX.read(arrayBuffer, { type: 'array' });
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const jsonData = XLSX.utils.sheet_to_json(worksheet);

    return jsonData;
  } catch (error) {
    console.error("Error loading pricelist from SharePoint:", error);
    return [];
  }
}