document.addEventListener("DOMContentLoaded", () => {
  const binaryData = localStorage.getItem("uploadedData");

  if (!binaryData) {
    alert("No dataset found! Please upload your data sheet on the home portal first.");
    window.location.href = "index.html";
    return;
  }

  // Parse Excel Sheet
  const workbook = XLSX.read(binaryData, { type: "binary" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

  const stationsList = [];
  const groupsSet = new Set();

  // Mapping starting from row index 4 matching GFM matrix layout structure
  for (let i = 4; i < rawRows.length; i++) {
    const row = rawRows[i];
    if (!row || row.length === 0 || !row[1]) continue;

    const stationName = row[1].toString().trim();
    if (stationName.toUpperCase() === "TOTAL" || stationName.toUpperCase().includes("TOTALS")) {
      continue;
    }

    let currentGroup = "General System";
    // Check backwards to find group name headers if this row cell entry is empty
    for (let k = i; k >= 4; k--) {
      if (rawRows[k][0] && rawRows[k][0].toString().trim() !== "") {
        currentGroup = rawRows[k][0].toString().trim();
        break;
      }
    }

    groupsSet.add(currentGroup);

    const petrolDip = parseFloat(row[2]) || 0;
    const dieselDip = parseFloat(row[3]) || 0;
    const petrolStatus = row[8] ? row[8].toString().trim().toUpperCase() : "OK";
    const dieselStatus = row[9] ? row[9].toString().trim().toUpperCase() : "OK";
    const machineReport = row[10] ? row[10].toString().trim() : "MACHINE OK";
    const petrolCapacity = parseFloat(row[12]) || 0;
    const dieselCapacity = parseFloat(row[13]) || 0;

    stationsList.push({
      group: currentGroup,
      station: stationName,
      petrolDip: petrolDip,
      dieselDip: dieselDip,
      petrolStatus: petrolStatus,
      dieselStatus: dieselStatus,
      machineStatus: machineReport,
      petrolCap: petrolCapacity,
      dieselCap: dieselCapacity
    });
  }

  // Populate dynamic unique Group Filter Dropdown options
  const groupFilterSelect = document.getElementById("groupFilter");
  groupsSet.forEach(groupName => {
    const opt = document.createElement("option");
    opt.value = groupName;
    opt.innerText = groupName;
    groupFilterSelect.appendChild(opt);
  });

  const statusFilterSelect = document.getElementById("statusFilter");
  const tableBody = document.getElementById("reportTableBody");

  // Filter Engine Handler
  const renderFilteredReport = () => {
    const selectedStatus = statusFilterSelect.value;
    const selectedGroup = groupFilterSelect.value;

    let filtered = stationsList;

    // Filter by group condition
    if (selectedGroup !== "ALL") {
      filtered = filtered.filter(s => s.group === selectedGroup);
    }

    // Filter by system flags condition
    if (selectedStatus === "DRY") {
      filtered = filtered.filter(s => s.petrolStatus === "DRY" || s.dieselStatus === "DRY");
    } else if (selectedStatus === "ISSUE") {
      filtered = filtered.filter(s => s.machineStatus.toUpperCase() !== "MACHINE OK" && s.machineStatus.trim() !== "");
    }

    // Populate lines to UI Document
    if (filtered.length === 0) {
      tableBody.innerHTML = `<tr><td colspan="7" style="text-align:center; padding:30px; color:#ef4444;">No matching operational rows found for selected parameters.</td></tr>`;
      document.getElementById("reportMeta").innerText = `Showing 0 entries`;
      return;
    }

    document.getElementById("reportMeta").innerText = `Showing ${filtered.length} matching tracking stations`;

    tableBody.innerHTML = filtered.map(s => {
      const isDry = s.petrolStatus === "DRY" || s.dieselStatus === "DRY";
      const styleModifier = isDry ? 'style="color: #ef4444; font-weight: bold;"' : '';
      
      return `
        <tr ${styleModifier}>
          <td style="color:#00d4ff;">${s.group}</td>
          <td><strong>${s.station}</strong></td>
          <td>${s.petrolDip.toLocaleString()} L</td>
          <td style="color:#9ca3af;">${s.petrolCap.toLocaleString()} L</td>
          <td>${s.dieselDip.toLocaleString()} L</td>
          <td style="color:#9ca3af;">${s.dieselCap.toLocaleString()} L</td>
          <td style="color: ${s.machineStatus.toUpperCase().includes('OK') ? '#10b981' : '#fbbf24'}">${s.machineStatus}</td>
        </tr>
      `;
    }).join("");
  };

  // Event bindings
  statusFilterSelect.addEventListener("change", renderFilteredReport);
  groupFilterSelect.addEventListener("change", renderFilteredReport);

  // Default Execution Initialization
  renderFilteredReport();
});