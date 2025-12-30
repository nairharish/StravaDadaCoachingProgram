/********************/
/*UTILS             */
/********************/
function getWeekStartDate_(date) {
  const d = new Date(date);
  const day = d.getDay(); // 0 = Sun, 1 = Mon, ...
  const diff = d.getDate() - day + (day === 0 ? -6 : 1); // Monday start
  return new Date(d.setDate(diff));
}

function getWeekEndDate_(weekStartDate) {
  const d = new Date(weekStartDate);
  d.setDate(d.getDate() + 6);
  return d;
}

function gs(value, decimals) {
  return Number(Math.round(value + "e" + decimals) + "e-" + decimals);
}

function mapRowToObject_(row, headerMap) {
  const obj = {};

  Object.keys(headerMap).forEach(header => {
    const colIndex = headerMap[header] - 1;
    obj[header] = row[colIndex];
  });

  return obj;
}

function writeRowByHeader_(sheet, rowIndex, rowObject, headerMap) {
  Object.keys(rowObject).forEach(header => {
    const colIndex = headerMap[header];
    if (!colIndex) return; // ignore unknown headers

    sheet.getRange(rowIndex, colIndex).setValue(rowObject[header]);
  });
}



//Add coach attention flag
function deriveCoachAttentionFlag_(trainingLoadIndicator) {
  switch (trainingLoadIndicator) {
    case "Load ↑ (Good)":
      return "🟢 On Track";
    case "Overload Risk":
      return "🔴 Attention";
    case "Load ↓":
      return "🟡 Reduced Load";
    default:
      return "🟡 Monitor";
  }
}


