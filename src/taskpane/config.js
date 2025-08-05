export const CONFIG = {
    API_URL: "https://openrouter.ai/api/v1/chat/completions",
    API_KEY: "",
    AI_MODEL: "google/gemini-2.5-flash-lite",
    TENANT_URL: "",
    TENANT_ID: "", 
    CLIENT_ID: "",
    CLIENT_SECRET: "",
    SITE_URL: "",
    FILE_PATH: "",
    COLUMN_NAMES: {
        kategorie_instalacji: ["Kategorie instalacji", "INST"],
        filtr_asortymentu: ["Filtr asortymentu", "Asortyment"],
        opis: ["Opis", "Description"],
        producent: ["Producent", "Manufacturer"],
        typ: ["Typ", "Type"],
        jednostka_miary: ["JM", "Jednostka miary", "J.M."],
        kod_budzetowy: ["Kod budżetowy", "Kody budżetowe", "Budżet"],
        cena_materialu: ["Cena jednostkowa Materiał KOSZTY [PLN]", "Cena jednostkowa Materiał KOSZTY ", "Cena jednostkowa Materiał KOSZTY\n[PLN]", "Cena materiału"],
        cena_robocizny: ["Cena jednostkowa Robocizna KOSZTY [PLN]", "Cena jednostkowa Robocizna [PLN]", "Cena jednostkowa Robocizna KOSZTY\n[PLN]", "Cena robocizny"],
        // Kolumny testowe
        dane_ai_wyslane: ["Dane wysłane do AI"],
        dane_ai_otrzymane: ["Dane otrzymane z AI"],
        komentarz_ai: ["Komentarz AI"]
    }
};