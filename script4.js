const ExcelJS = require("exceljs");

async function joinExcelWithMapping() {
  const config = {
    file1: "FTTH FAULTS 2026(1-900).xlsx",
    file2: "apex.xlsx",
    joinKey1: "رقم طلب العطل",
    joinKey2: "Fault Number",
    columnsToAdd: [
      { columnName: "Actual Close Date", newColumnName: "تاريخ العطل" },
      { columnName: "Geo Region", newColumnName: "المنطقة" },
      { columnName: "Geo District", newColumnName: "المحافظة" },
      { columnName: "Technical Contractor", newColumnName: "الشركة الفنية" },
      { columnName: "Account Name", newColumnName: "اسم المشترك" },
    ],
    outputFile: "joined_result.xlsx",
  };

  const columnsToRemoveFromBase = [
    "ID",
    "Start time",
    "Name",
    "Last modified time",
    "المحافظة",
    "الشركة الفنية",
  ];

  const workbook1 = new ExcelJS.Workbook();
  const workbook2 = new ExcelJS.Workbook();

  await workbook1.xlsx.readFile(config.file1);
  await workbook2.xlsx.readFile(config.file2);

  const sheet1 = workbook1.getWorksheet(1);
  const sheet2 = workbook2.getWorksheet(1);

 
  const cleanKey = (v) => {
    if (v === null || v === undefined) return "";
    let str = String(v);
    str = str.replace(/[\s'"`،\u064b-\u065F\u0640]/g, '');
    str = str.replace(/^0+/, '');
    const arabicNumbers = ['٠','١','٢','٣','٤','٥','٦','٧','٨','٩'];
    const englishNumbers = ['0','1','2','3','4','5','6','7','8','9'];
    arabicNumbers.forEach((num, idx) => str = str.replace(new RegExp(num,'g'), englishNumbers[idx]));
    return str.trim().toUpperCase();
  };

  const clean = (v) => (v === null || v === undefined ? "" : String(v).trim());

  
  const dataMap2 = new Map();
  const headers2 = [];
  sheet2.getRow(1).eachCell(c => headers2.push(clean(c.value)));

  sheet2.eachRow((row, n) => {
    if (n === 1) return;
    const obj = {};
    row.eachCell({ includeEmpty: true }, (c, i) => obj[headers2[i - 1]] = c.value);
    const key = cleanKey(obj[config.joinKey2]);
    if (key) dataMap2.set(key, obj);
  });

  
  const outWb = new ExcelJS.Workbook();
  const outSheet = outWb.addWorksheet("Merged Data");

  const headers1 = [];
  sheet1.getRow(1).eachCell(c => headers1.push(clean(c.value)));

  const filteredHeaders1 = headers1.filter(h => !columnsToRemoveFromBase.includes(h));
  const joinIdx = filteredHeaders1.indexOf(config.joinKey1);
  if (joinIdx === -1) throw new Error(`Column "${config.joinKey1}" not found`);

  const finalHeader = [
    ...filteredHeaders1.slice(0, joinIdx + 1),
    ...config.columnsToAdd.map(c => c.newColumnName),
    ...filteredHeaders1.slice(joinIdx + 1),
  ];

  const headerRow = outSheet.addRow(finalHeader);
  const faultColIndex = finalHeader.indexOf(config.joinKey1) + 1;

  const allRows = [];
  const faultCounter = {};

  sheet1.eachRow((row, n) => {
    if (n === 1) return;

    const baseValues = [];
    headers1.forEach((h, i) => {
      if (!columnsToRemoveFromBase.includes(h)) {
        const val = row.getCell(i + 1).value;
        baseValues.push(val !== null && val !== undefined && val.toString().trim() !== "" ? val : "N/A");
      }
    });

    let originalKey = baseValues[joinIdx];
    let cleanKeyValue = cleanKey(originalKey);

    faultCounter[cleanKeyValue] = (faultCounter[cleanKeyValue] || 0) + 1;

    const match = dataMap2.get(cleanKeyValue);

    const added = config.columnsToAdd.map(c => {
      if (match && match[c.columnName] !== undefined && match[c.columnName] !== null && match[c.columnName].toString().trim() !== "") {
        return match[c.columnName];
      } else {
        return "N/A";
      }
    });

    allRows.push({
      key: cleanKeyValue,
      originalKey: originalKey,
      data: [...baseValues.slice(0, joinIdx + 1), ...added, ...baseValues.slice(joinIdx + 1)]
    });
  });

  const dup = allRows.filter(r => faultCounter[r.key] > 1);
  const uniq = allRows.filter(r => faultCounter[r.key] === 1);
  dup.sort((a, b) => a.key.localeCompare(b.key));
  const finalRows = [...dup, ...uniq];

  const centerStyle = {
    alignment: { horizontal: "center", vertical: "middle" },
    border: { top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" } }
  };

  headerRow.eachCell(c => {
    Object.assign(c, centerStyle);
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "4F81BD" } };
    c.font = { color: { argb: "FFFFFF" }, bold: true };
  });

  finalRows.forEach(r => {
    const excelRow = outSheet.addRow(r.data);
    excelRow.eachCell(c => {
      Object.assign(c, centerStyle);
      if (c.value === null || c.value === undefined || c.value.toString().trim() === "") {
        c.value = "N/A";
      }
    });

    const cellVal = excelRow.getCell(faultColIndex).value;
    if (faultCounter[r.key] > 1 && cellVal !== null && cellVal !== undefined && cellVal.toString().trim() !== "") {
      excelRow.getCell(faultColIndex).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFC0CB" } };
    }
  });

  outSheet.columns.forEach(column => {
    let maxLength = 0;
    column.eachCell({ includeEmpty: true }, cell => {
      const cellLength = cell.value ? cell.value.toString().length : 0;
      if (cellLength > maxLength) maxLength = cellLength;
    });
    column.width = Math.min(Math.max(maxLength + 2, 10), 50);
  });

  await outWb.xlsx.writeFile(config.outputFile);
  console.log("✅ The report has been created");
}

joinExcelWithMapping().catch(console.error);
