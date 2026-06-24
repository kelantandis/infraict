// --- CONFIGURATION ---
const SPREADSHEET_ID = "14Lkg6De0j_YgOT3_Gy2OR_miLrWjNKRDSPGs_XfjJvM";
const CLINIC_NAME_RANGE = "D2:Z2";
const PASSWORD_SHEET_NAME = "Password";
const PASSWORD_RANGE = "A2:B20";

// --- SMART DATA MAPPING GENERATOR ---
function createDataMap() {
  let map = {};

  // 1. Status Klinik (Row 3)
  map[3] = "statusKlinik";

  // 2. Staff (Rows 5-15)
  const staffFields = [
    "pakarPergigian",
    "pegawaiTetap",
    "pegawaiKontrak",
    "juruterapi",
    "juruteknologi",
    "pppTetap",
    "pppKontrak",
    "ppkTetap",
    "ppkKontrak",
    "pembantuTadbir",
    "jumlahStaf",
  ];
  staffFields.forEach((f, i) => (map[5 + i] = f));

  // 3. Kaunter (Rows 18-19)
  map[18] = "bilMyKadReader";
  map[19] = "bilLaptopKaunter";

  // Helper for Device Blocks
  function mapDevices(type, count, startRow) {
    const fields = [
      "hostname",
      "statusAset",
      "jenisSambungan",
      "download",
      "upload",
      "adaPrinter",
      "statusPrinter",
    ];
    const ucType = type.charAt(0).toUpperCase() + type.slice(1);

    for (let i = 1; i <= count; i++) {
      fields.forEach((field, index) => {
        map[startRow + index] = field + ucType + i;
      });
      startRow += 7;
    }
  }

  // Kaunter Devices
  mapDevices("laptopKaunter", 6, 20);
  map[62] = "bilDesktopKaunter";
  mapDevices("desktopKaunter", 6, 63);
  map[105] = "jumlahKomputerKaunter";

  // Rawatan Devices
  map[107] = "bilDCCU";
  map[108] = "bilLaptopRawatan";
  mapDevices("laptopRawatan", 15, 109);
  map[214] = "bilDesktopRawatan";
  mapDevices("desktopRawatan", 15, 215);

  // Totals & Footer
  map[320] = "jumlahKomputerRawatan";
  map[321] = "jumlahKomputerKeseluruhan";
  map[323] = "namaPIC";
  map[324] = "noTelPIC";

  return map;
}

const DATA_MAP = createDataMap();

// --- FUNCTIONS ---

function doGet(e) {
  let htmlTemplate = HtmlService.createTemplateFromFile("index");
  htmlTemplate.appUrl = ScriptApp.getService().getUrl();
  let html = htmlTemplate.evaluate();
  html.setTitle("Borang Kemaskini Data");
  html.addMetaTag("viewport", "width=device-width, initial-scale=1");
  return html;
}

function verifyPassword(daerahName, submittedPassword) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const passwordSheet = ss.getSheetByName(PASSWORD_SHEET_NAME);
    if (!passwordSheet) return false;
    const data = passwordSheet.getRange(PASSWORD_RANGE).getValues();
    let correctPassword = null;
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] == daerahName) {
        correctPassword = String(data[i][1]).trim();
        break;
      }
    }
    return (
      correctPassword && String(submittedPassword).trim() == correctPassword
    );
  } catch (e) {
    return false;
  }
}

function getClinicNames(daerahName, submittedPassword) {
  if (!verifyPassword(daerahName, submittedPassword)) return { error: "Error: Kata laluan salah." };

  const allDistricts = [
    'Kota Bharu', 'Bachok', 'Gua Musang', 'Jeli', 
    'Kuala Krai', 'Machang', 'Pasir Mas', 
    'Pasir Puteh', 'Tanah Merah', 'Tumpat'
  ];

  let targetDistricts = [];
  
  // 1. Determine which districts to fetch
  if (daerahName === 'Admin') {
    targetDistricts = allDistricts;
  } else {
    targetDistricts = [daerahName];
  }

  let clinicMap = {}; // Object to hold { "DistrictName": ["Clinic A", "Clinic B"] }

  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    
    targetDistricts.forEach(dist => {
      const sheet = ss.getSheetByName(dist);
      if (sheet) {
        // Read header row (D2:Z2)
        const range = sheet.getRange(CLINIC_NAME_RANGE);
        const names = range.getValues()[0].filter(name => String(name).trim() !== "");
        if (names.length > 0) {
          clinicMap[dist] = names;
        }
      }
    });
    
    return clinicMap; // Return the grouped object
    
  } catch (e) { return { error: `Error: ${e.message}` }; }
}

function findClinicColumn(sheet, clinicName) {
  const clinicNames = sheet.getRange(CLINIC_NAME_RANGE).getValues()[0];
  const startColumn = 4; // Column D
  for (let i = 0; i < clinicNames.length; i++) {
    if (String(clinicNames[i]).trim() === String(clinicName).trim()) {
      return i + startColumn;
    }
  }
  return -1;
}

function getClinicData(daerahName, clinicName) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(daerahName);
    if (!sheet) return { error: `Sheet "${daerahName}" not found.` };

    const colIndex = findClinicColumn(sheet, clinicName);
    if (colIndex === -1) return { error: `Clinic "${clinicName}" not found.` };

    // FETCH RANGE: Row 3 to 324 (Total 322 rows)
    const dataRange = sheet.getRange(3, colIndex, 322, 1);
    const values = dataRange.getValues();

    let returnData = {};
    for (const row in DATA_MAP) {
      const key = DATA_MAP[row];
      // Row 3 is index 0 in this array
      const arrayIndex = parseInt(row) - 3;
      if (values[arrayIndex]) {
        returnData[key] = values[arrayIndex][0];
      }
    }
    return returnData;
  } catch (e) {
    return { error: `Error: ${e.message}` };
  }
}

function saveData(formData) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet = ss.getSheetByName(formData.daerahName);
    if (!sheet) return `Error: Sheet "${formData.daerahName}" not found`;

    const colIndex = findClinicColumn(sheet, formData.clinicName);
    if (colIndex === -1)
      return `Error: Clinic "${formData.clinicName}" not found.`;

    // --- STABILITY FIX: READ-MODIFY-WRITE ---
    // 1. Get existing data from Row 3 to 324 (322 rows total)
    const range = sheet.getRange(3, colIndex, 322, 1);
    let currentValues = range.getValues();

    // 2. Modify only the rows mapped in our system
    for (const row in DATA_MAP) {
      const key = DATA_MAP[row];
      const arrayIndex = parseInt(row) - 3; // Row 3 = Index 0

      if (formData[key] !== undefined) {
        let value = formData[key];
        if (value === "Tiada") value = 0;

        // Update the array in memory
        currentValues[arrayIndex][0] = value;
      }
    }

    // 3. Write the updated array back to the sheet
    // This preserves any unmapped rows (like headers) in between data
    range.setValues(currentValues);

    return `Success! Data for ${formData.clinicName} has been updated.`;
  } catch (e) {
    return `Error in saveData: ${e.message}`;
  }
}

// --- SMART DASHBOARD (STATUS AWARE) ---
function getDashboardSummary(userDistrict) {
  const allDistricts = [
    'Kota Bharu', 'Bachok', 'Gua Musang', 'Jeli', 
    'Kuala Krai', 'Machang', 'Pasir Mas', 
    'Pasir Puteh', 'Tanah Merah', 'Tumpat'
  ];
  
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let dashboardData = {};

  let targetDistricts = [];
  if (userDistrict === 'Admin') {
    targetDistricts = allDistricts;
  } else {
    if (allDistricts.indexOf(userDistrict) > -1) {
      targetDistricts = [userDistrict];
    }
  }

  targetDistricts.forEach(districtName => {
    const sheet = ss.getSheetByName(districtName);
    if (!sheet) return;
    
    const lastCol = sheet.getLastColumn();
    if (lastCol < 4) return; 
    
    const bigData = sheet.getRange(1, 1, 324, lastCol).getValues();

    let clinics = [];
    
    for (let c = 3; c < lastCol; c++) {
      const clinicName = bigData[1][c];
      if (!clinicName) continue;
      
      // GET CLINIC STATUS (Row 3, Index 2)
      const clinicStatus = bigData[2][c];

      let filledCount = 0;
      let requiredCount = 0;

      // --- LOGIC A: IF CLINIC IS CLOSED ---
      if (clinicStatus === 'Ditutup Sementara (Renovasi)' || clinicStatus === 'Ditutup Kekal') {
        // Only 3 fields required: Status(Row 3), NamaPIC(323), NoTel(324)
        const rowsToCheck = [3, 323, 324];
        
        rowsToCheck.forEach(r => {
          requiredCount++;
          const val = bigData[r-1][c];
          if (isValid(val)) filledCount++;
        });
      } 
      // --- LOGIC B: IF CLINIC IS ACTIVE (Original Logic) ---
      else {
        // 1. Fixed Fields
        const fixedRows = [
          3, // Status
          5,6,7,8,9,10,11,12,13,14,15, // Staff
          18, 19, 62, 107, 108, 214, // Device Qty
          323, 324 // PIC
        ];

        fixedRows.forEach(r => {
          requiredCount++;
          const val = bigData[r-1][c];
          if (isValid(val)) filledCount++;
        });

        // 2. Dynamic Fields (Same helper as before)
        const calcDynamic = (qtyRow, startRow, maxLimit) => {
          let qty = parseInt(bigData[qtyRow-1][c]); 
          if (isNaN(qty) || qty < 0) qty = 0;
          if (qty > maxLimit) qty = maxLimit; 

          for (let i = 0; i < qty; i++) {
            const deviceStartRow = startRow + (i * 7);
            for (let field = 0; field < 7; field++) {
              requiredCount++;
              const val = bigData[(deviceStartRow + field) - 1][c];
              if (isValid(val)) filledCount++;
            }
          }
        };

        calcDynamic(19, 20, 6);   // Laptop Kaunter
        calcDynamic(62, 63, 6);   // Desktop Kaunter
        calcDynamic(108, 109, 15); // Laptop Rawatan
        calcDynamic(214, 215, 15); // Desktop Rawatan
      }

      let percentage = 0;
      if (requiredCount > 0) {
        percentage = Math.round((filledCount / requiredCount) * 100);
      }
      
      clinics.push({
        name: clinicName,
        pic: bigData[322][c] || "Belum ada PIC",
        percent: percentage,
        status: clinicStatus // <--- SENDING STATUS TO FRONTEND
      });
    }
    
    if (clinics.length > 0) {
      dashboardData[districtName] = clinics;
    }
  });
  
  return dashboardData;
}

function isValid(val) {
  return (val !== "" && val !== null && val !== undefined);
}

// Helper to check if a cell is "filled"
function isValid(val) {
  return (val !== "" && val !== null && val !== undefined);
}
