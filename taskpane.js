// =====================================
// CONFIGURATION
// =====================================
const XANO_BASE_URL = "https://x74i-wc2l-g5ac.p7.xano.io/api:fScEgDW5:TEST/Synchro_GoogleSheet_Xano";
const XANO_DELETE_URL = "https://x74i-wc2l-g5ac.p7.xano.io/api:fScEgDW5:TEST/delete_records_from_sheet";

// =====================================
// FONCTIONS PRINCIPALES
// =====================================
async function deleteRecords() {
  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const usedRange = sheet.getUsedRange();
      usedRange.load("values,rowCount,columnCount");
      await context.sync();

      if (usedRange.rowCount <= 2) return { success: true, details: "Aucune donnée à supprimer" };

      const ids = [];
      for (let i = 2; i < usedRange.rowCount; i++) {
        const id = usedRange.values[i][0];
        if (id) ids.push(id);
      }

      const fileStatId = usedRange.values[2][20] || "";

      const payload = { id: ids, file_stat_id: fileStatId };

      const response = await fetch(XANO_DELETE_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Data-Source": "mode_test" },
        body: JSON.stringify(payload)
      });

      const responseText = await response.text();
      if (!response.ok) return { success: false, details: responseText };

      return { success: true, details: ids.length + " enregistrements supprimés" };
    });
  } catch (error) {
    return { success: false, details: error.toString() };
  }
}

async function syncData() {
  try {
    return await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const usedRange = sheet.getUsedRange();
      usedRange.load("values,rowCount,columnCount");
      await context.sync();

      if (usedRange.rowCount <= 2) return { success: true, details: "Aucune donnée à synchroniser" };

      const batch = [];
      for (let i = 2; i < usedRange.rowCount; i++) {
        const row = usedRange.values[i];
        batch.push({
          id: row[0] || "",
          Hotel_Brand: row[3] || "",
          Hotel_Mega_Code: row[4] || "",
          Hotel_Name: row[5] || "",
          Product_Brand: row[9] || "",
          Product_Description: row[10] || "",
          Product_Code: row[11] || "",
          Conditioning_Coefficients: row[12] || 0,
          Billing_Unit: row[13] || "",
          Capacity_Weight: row[14] || 0,
          Quantity_Billing_Unit: row[15] || 0,
          Distributor_Turnover: row[16] || 0,
          Manufacturer_Contract_Price: row[17] || 0,
          Manufacturer_Turnover: row[18] || 0,
          Negociated_Remuneration: row[19] || 0,
          file_stats_id: row[20] || "",
          manufacturer_id: row[21] || "",
          product_id: row[22] || ""
        });
      }

      const payload = { List_googleSheet: batch };

      const response = await fetch(XANO_BASE_URL, {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Data-Source": "mode_test" },
        body: JSON.stringify(payload)
      });

      const responseText = await response.text();
      if (!response.ok) return { success: false, details: responseText };

      return { success: true, details: batch.length + " enregistrements synchronisés" };
    });
  } catch (error) {
    return { success: false, details: error.toString() };
  }
}

// =====================================
// BOUTON UNIQUE - SUPPRESSION + SYNCHRO
// =====================================
async function runFullSync() {
  const deleteResult = await deleteRecords();
  if (!deleteResult.success) return deleteResult;

  const syncResult = await syncData();
  if (!syncResult.success) return syncResult;

  return { success: true, details: "Suppression et synchronisation terminées avec succès !" };
}

// =====================================
// EXPORT POUR LE BOUTON DU HTML
// =====================================
if (typeof window !== "undefined") window.runFullSync = runFullSync;
