document.addEventListener("DOMContentLoaded", () => {
  const binaryData = localStorage.getItem("uploadedData");

  if (!binaryData) {
    alert("No dataset found! Please upload your data sheet on the home portal first.");
    window.location.href = "index.html";
    return;
  }

  // Parse Excel workbook
  const workbook = XLSX.read(binaryData, { type: "binary" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

  const stationsList = [];
  let currentGroup = "";

  // Iteration matches template parameters (Index 4 data entry start point)
  for (let i = 4; i < rawRows.length; i++) {
    const row = rawRows[i];
    if (!row || row.length === 0 || !row[1]) continue;

    const stationName = row[1].toString().trim();
    if (stationName.toUpperCase() === "TOTAL" || stationName.toUpperCase().includes("TOTALS")) {
      continue;
    }

    if (row[0] && row[0].toString().trim() !== "") {
      currentGroup = row[0].toString().trim();
    }

    const petrolDip = parseFloat(row[2]) || 0;
    const dieselDip = parseFloat(row[3]) || 0;
    const companyBrand = row[11] ? row[11].toString().trim().toUpperCase() : "UNASSIGNED";
    const petrolCapacity = parseFloat(row[12]) || 1;
    const dieselCapacity = parseFloat(row[13]) || 1;

    stationsList.push({
      group: currentGroup,
      station: stationName,
      petrolDip: petrolDip,
      dieselDip: dieselDip,
      company: companyBrand,
      petrolCap: petrolCapacity,
      dieselCap: dieselCapacity
    });
  }

  // Aggregation Framework Objects
  let aggregatePetrolStock = 0, aggregateDieselStock = 0;
  let aggregatePetrolCap = 0, aggregateDieselCap = 0;
  
  const companyMetrics = {};
  const groupMetrics = {};

  stationsList.forEach(s => {
    aggregatePetrolStock += s.petrolDip;
    aggregateDieselStock += s.dieselDip;
    aggregatePetrolCap += s.petrolCap;
    aggregateDieselCap += s.dieselCap;

    // Supplier Calculations
    if (!companyMetrics[s.company]) {
      companyMetrics[s.company] = { petrol: 0, diesel: 0 };
    }
    companyMetrics[s.company].petrol += s.petrolDip;
    companyMetrics[s.company].diesel += s.dieselDip;

    // Logistics Group Calculations
    if (!groupMetrics[s.group]) {
      groupMetrics[s.group] = { petrol: 0, diesel: 0, pCap: 0, dCap: 0, count: 0 };
    }
    groupMetrics[s.group].petrol += s.petrolDip;
    groupMetrics[s.group].diesel += s.dieselDip;
    groupMetrics[s.group].pCap += s.petrolCap;
    groupMetrics[s.group].dCap += s.dieselCap;
    groupMetrics[s.group].count++;
  });

  // Display Summary Text Values
  document.getElementById("petrolCapSum").innerText = `${Math.round(aggregatePetrolCap).toLocaleString()} L`;
  document.getElementById("dieselCapSum").innerText = `${Math.round(aggregateDieselCap).toLocaleString()} L`;
  
  const globalPetrolRatio = ((aggregatePetrolStock / aggregatePetrolCap) * 100).toFixed(1);
  const globalDieselRatio = ((aggregateDieselStock / aggregateDieselCap) * 100).toFixed(1);
  
  document.getElementById("avgPetrolSat").innerText = `${globalPetrolRatio}%`;
  document.getElementById("avgDieselSat").innerText = `${globalDieselRatio}%`;

  // Render Storage Aggregation Matrix Table
  let tableHTML = `
    <table style="width: 100%; border-collapse: collapse; text-align: left; color: white; font-size: 14px;">
      <thead>
        <tr style="background: #111827; border-bottom: 2px solid rgba(255,255,255,0.1);">
          <th style="padding: 12px;">Logistics Management Group</th>
          <th style="padding: 12px;">Stations Count</th>
          <th style="padding: 12px;">Petrol Saturation</th>
          <th style="padding: 12px;">Diesel Saturation</th>
        </tr>
      </thead>
      <tbody>
  `;

  Object.keys(groupMetrics).forEach(groupName => {
    const g = groupMetrics[groupName];
    const pPct = ((g.petrol / g.pCap) * 100).toFixed(1);
    const dPct = ((g.diesel / g.dCap) * 100).toFixed(1);
    tableHTML += `
      <tr style="border-bottom: 1px solid rgba(255,255,255,0.05); background: rgba(30, 41, 59, 0.3);">
        <td style="padding: 12px; font-weight: bold; color: #00d4ff;">${groupName}</td>
        <td style="padding: 12px;">${g.count}</td>
        <td style="padding: 12px; color: #00d4ff;">${pPct}%</td>
        <td style="padding: 12px; color: #fbbf24;">${dPct}%</td>
      </tr>
    `;
  });
  tableHTML += `</tbody></table>`;
  document.getElementById("groupTableContainer").innerHTML = tableHTML;

  // Global Chart Layout Defaults
  Chart.defaults.color = '#9ca3af';
  Chart.defaults.font.family = "'Segoe UI', sans-serif";

  // Chart A: Brand Supplier Share 
  const distinctBrands = Object.keys(companyMetrics);
  new Chart(document.getElementById("brandShareChart"), {
    type: 'bar',
    data: {
      labels: distinctBrands,
      datasets: [
        { label: 'Petrol Vol (L)', data: distinctBrands.map(b => companyMetrics[b].petrol), backgroundColor: '#00d4ff' },
        { label: 'Diesel Vol (L)', data: distinctBrands.map(b => companyMetrics[b].diesel), backgroundColor: '#fbbf24' }
      ]
    },
    options: {
      responsive: true,
      scales: {
        x: { grid: { display: false } },
        y: { grid: { color: "rgba(255,255,255,0.05)" } }
      }
    }
  });

  // Chart B: Petrol Vol vs Capacity Comparison
  new Chart(document.getElementById("petrolVolVsCap"), {
    type: 'radar',
    data: {
      labels: Object.keys(groupMetrics),
      datasets: [
        { label: 'Available Petrol', data: Object.keys(groupMetrics).map(g => groupMetrics[g].petrol), borderColor: '#00d4ff', backgroundColor: 'rgba(0, 212, 255, 0.1)' },
        { label: 'Max Capacity Limit', data: Object.keys(groupMetrics).map(g => groupMetrics[g].pCap), borderColor: '#9ca3af', backgroundColor: 'rgba(156, 163, 175, 0.05)' }
      ]
    },
    options: {
      responsive: true,
      plugins: { legend: { position: 'bottom' } },
      scales: { r: { grid: { color: "rgba(255,255,255,0.05)" }, angleLines: { color: "rgba(255,255,255,0.05)" } } }
    }
  });

  // Chart C: Diesel Vol vs Capacity Comparison
  new Chart(document.getElementById("dieselVolVsCap"), {
    type: 'radar',
    data: {
      labels: Object.keys(groupMetrics),
      datasets: [
        { label: 'Available Diesel', data: Object.keys(groupMetrics).map(g => groupMetrics[g].diesel), borderColor: '#fbbf24', backgroundColor: 'rgba(251, 191, 36, 0.1)' },
        { label: 'Max Capacity Limit', data: Object.keys(groupMetrics).map(g => groupMetrics[g].dCap), borderColor: '#9ca3af', backgroundColor: 'rgba(156, 163, 175, 0.05)' }
      ]
    },
    options: {
      responsive: true,
      plugins: { legend: { position: 'bottom' } },
      scales: { r: { grid: { color: "rgba(255,255,255,0.05)" }, angleLines: { color: "rgba(255,255,255,0.05)" } } }
    }
  });
});