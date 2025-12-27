function groupConnectedIDs() {
  const ss = SpreadsheetApp.openById('1FHKwJ-zRu8Wuv9hDtsV_KV6QTqC_9mFLzQZhRIWjQGI');
  const sheet = ss.getSheetByName('adhoc_BI');

  // Đọc data từ G2:H (bỏ header)
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    sheet.getRange('K2:L').clearContent();
    return;
  }

  const data = sheet.getRange(2, 7, lastRow - 1, 2).getValues();

  // Union-Find structure
  const parents = {};

  // Helper: Find root parent với path compression
  function find(id) {
    if (!parents[id]) {
      parents[id] = id;
    }
    if (parents[id] !== id) {
      parents[id] = find(parents[id]); // Path compression
    }
    return parents[id];
  }

  // Helper: Union 2 ids
  function union(id1, id2) {
    const root1 = find(id1);
    const root2 = find(id2);
    if (root1 !== root2) {
      parents[root2] = root1; // Gán root2 về root1
    }
  }

  // Build unions từ data
  for (let i = 0; i < data.length; i++) {
    const idA = String(data[i][0]).trim();
    const idB = String(data[i][1]).trim();

    if (idA && idB) {
      union(idA, idB);
    }
  }

  // Collect tất cả unique ids
  const allIds = new Set();
  for (let i = 0; i < data.length; i++) {
    const idA = String(data[i][0]).trim();
    const idB = String(data[i][1]).trim();
    if (idA) allIds.add(idA);
    if (idB) allIds.add(idB);
  }

  // Map root → group number
  const rootToGroup = {};
  let groupCounter = 1;

  const output = [];

  for (let id of allIds) {
    const root = find(id);

    // Assign group number cho root này nếu chưa có
    if (!rootToGroup[root]) {
      rootToGroup[root] = groupCounter++;
    }

    output.push([id, rootToGroup[root]]);
  }

  // Sort: group trước, id sau
  output.sort((a, b) => {
    if (a[1] !== b[1]) {
      return a[1] - b[1]; // Sort by group
    }
    return a[0].localeCompare(b[0]); // Sort by id (string comparison)
  });

  // Clear old data
  sheet.getRange('K2:L').clearContent();

  // Write output to K2:L
  if (output.length > 0) {
    sheet.getRange(2, 11, output.length, 2).setValues(output);
  }

  Logger.log(`Processed ${allIds.size} unique IDs into ${groupCounter - 1} groups`);
}
