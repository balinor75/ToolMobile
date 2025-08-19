// Importa moduli da Deno standard e SheetJS
import { readCSVObjects } from "https://deno.land/x/csv/mod.ts";
import * as XLSX from "https://cdn.sheetjs.com/xlsx-0.20.0/package/xlsx.mjs";

// Funzione per calcolare il campo Prodotto
function calcolaProdotto(simType: string, dateSale: Date): string {
  const cutoff = new Date("2025-05-22");
  if (simType === "PLUGIN CARD") {
    return dateSale < cutoff ? "60A007" : "60A009";
  } else if (simType === "ESIM") {
    return dateSale < cutoff ? "70A009" : "70A011";
  }
  return "";
}

// Leggi il file CSV
const inputFile = Deno.args[0];
const outputDate = new Date();
const outputFile = `SALES_${outputDate.toISOString().slice(0, 10)}.xlsx`;

const file = await Deno.open(inputFile);
const rows = await readCSVObjects(file);
file.close();

// Aggregazione
const aggregati = new Map<string, { cod_vendor_comsy: string, date_sale: string, Prodotto: string, num_sale: number }>();

for (const row of rows) {
  const dateSale = new Date(row["DATE_SALE"]);
  const prodotto = calcolaProdotto(row["SIM_TYPE"], dateSale);
  const key = `${row["COD_VENDOR_COMSY"]}|${dateSale.toISOString().slice(0, 10)}|${prodotto}`;
  const numSales = parseInt(row["NUM_SALES"]) || 0;

  if (!aggregati.has(key)) {
    aggregati.set(key, {
      cod_vendor_comsy: row["COD_VENDOR_COMSY"],
      date_sale: dateSale.toISOString().slice(0, 10).replace(/-/g, "/"),
      Prodotto: prodotto,
      num_sale: numSales,
    });
  } else {
    aggregati.get(key)!.num_sale += numSales;
  }
}

// Prepara dati per XLSX
const outputData = Array.from(aggregati.values()).map(row => ({
  cod_vendor_comsy: row.cod_vendor_comsy,
  date_sale: row.date_sale,
  num_sale: row.num_sale,
  Prodotto: row.Prodotto,
}));

const worksheet = XLSX.utils.json_to_sheet(outputData);
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, "Sales");

XLSX.writeFile(workbook, outputFile);
console.log(`✅ File generato: ${outputFile}`);
