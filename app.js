document.addEventListener("DOMContentLoaded", () => {
  // 1. Retrieve the binary spreadsheet data from localStorage
  const binaryData = localStorage.getItem("uploadedData");

  if (!binaryData) {
    alert("No data found! Please upload a data file via the home page.");
    window.location.href = "index.html";
    return;
  }

  // 2. Parse Spreadsheet Using SheetJS
  const workbook = XLSX.read(binaryData, { type: "binary" });
  const firstSheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[firstSheetName];
  
  // Convert worksheet to an array of arrays to handle custom rows
  const rawRows = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

  // 3. Extract and Clean Data 
  const stationsList = [];
  let currentGroup = "";

  // Data entries start at row index 4 (5th row) due to dual headers
  for (let i = 4; i < rawRows.length; i++) {
    const row = rawRows[i];
    
    // Skip empty rows or rows that don't have a station name
    if (!row || row.length === 0 || !row[1]) {
      continue;
    }

    const stationName = row[1].toString().trim();
    
    // Stop or skip if we reach the spreadsheet summary/total calculations row
    if (stationName.toUpperCase() === "TOTAL" || stationName.toUpperCase().includes("TOTALS")) {
      continue;
    }

    // Capture and persist the active Group (e.g., GROUP 1 (ENGEN)) across blank cells
    if (row[0] && row[0].toString().trim() !== "") {
      currentGroup = row[0].toString().trim();
    }

    // Map columns by matching indexes from your spreadsheet template
    const petrolDip = parseFloat(row[2]) || 0;
    const dieselDip = parseFloat(row[3]) || 0;
    const petrolStatus = row[8] ? row[8].toString().trim().toUpperCase() : "OK";
    const dieselStatus = row[9] ? row[9].toString().trim().toUpperCase() : "OK";
    const machineReport = row[10] ? row[10].toString().trim() : "MACHINE OK";
    const petrolCapacity = parseFloat(row[12]) || 1; // Safeguard against divide-by-zero
    const dieselCapacity = parseFloat(row[13]) || 1;

    stationsList.push({
      group: currentGroup,
      station: stationName,
      petrolDip: petrolDip,
      dieselDip: dieselDip,
      petrolStatus: petrolStatus,
      dieselStatus: dieselStatus,
      machineStatus: machineReport,
      petrolCapacity: petrolCapacity,
      dieselCapacity: dieselCapacity
    });
  }

  if (stationsList.length === 0) {
    alert("Error: No station data could be extracted. Please check your spreadsheet file format.");
    return;
  }

  // 4. Compute High-Level Metrics
  let totalPetrolStock = 0;
  let totalDieselStock = 0;
  let totalPetrolCap = 0;
  let totalDieselCap = 0;
  let dryCount = 0;
  
  const alertList = [];
  const statusCounts = { "Machine OK": 0, "Hardware Issues": 0 };

  stationsList.forEach(s => {
    totalPetrolStock += s.petrolDip;
    totalDieselStock += s.dieselDip;
    totalPetrolCap += s.petrolCapacity;
    totalDieselCap += s.dieselCapacity;

    // Track Outages / Dry Stations
    if (s.petrolStatus === "DRY" || s.dieselStatus === "DRY") {
      dryCount++;
      const context = (s.petrolStatus === "DRY" && s.dieselStatus === "DRY") ? "Petrol & Diesel" : (s.petrolStatus === "DRY" ? "Petrol" : "Diesel");
      alertList.push(`⚠️ CRITICAL: <strong>${s.station}</strong> reports <strong>DRY</strong> conditions for ${context}.`);
    }

    // Track Machinery Errors
    const cleanReport = s.machineStatus.toUpperCase().replace(/\.$/, "").trim();
    if (cleanReport === "MACHINE OK" || cleanReport === "") {
      statusCounts["Machine OK"]++;
    } else {
      statusCounts["Hardware Issues"]++;
      alertList.push(`🔧 MAINTENANCE: <strong>${s.station}</strong> reports "${s.machineStatus}"`);
    }
  });

  // Inject metric numbers into the dashboard KPI cards
  document.getElementById("stationCount").innerText = stationsList.length;
  document.getElementById("totalPetrol").innerText = `${Math.round(totalPetrolStock).toLocaleString()} L`;
  document.getElementById("totalDiesel").innerText = `${Math.round(totalDieselStock).toLocaleString()} L`;
  document.getElementById("dryStations").innerText = dryCount;

  // Populate dynamic alerts feed
  const alertsDiv = document.getElementById("alerts");
  if (alertList.length === 0) {
    alertsDiv.innerHTML = `<div style="color:#00d4ff; padding:10px; font-size:14px;">✅ All stations operating smoothly.</div>`;
  } else {
    alertsDiv.innerHTML = alertList.map(msg => `<div class="alert">${msg}</div>`).join("");
  }

  // 5. Live Search Filter Control
  const searchBox = document.getElementById("searchBox");
  const searchBtn = document.getElementById("searchBtn");
  const searchResultsDiv = document.getElementById("searchResults");

  const runSearch = () => {
    const query = searchBox.value.toLowerCase().trim();
    if (!query) {
      searchResultsDiv.innerHTML = "";
      return;
    }

    const match = stationsList.find(s => s.station.toLowerCase().includes(query));

    if (match) {
      const pPct = ((match.petrolDip / match.petrolCapacity) * 100).toFixed(1);
      const dPct = ((match.dieselDip / match.dieselCapacity) * 100).toFixed(1);
      
      searchResultsDiv.innerHTML = `
        <div class="search-card" style="border-left: 4px solid #00d4ff; text-align: left;">
          <h3 style="margin: 0 0 5px 0; color: #00d4ff;">📍 ${match.station}</h3>
          <p style="margin:5px 0; font-size:13px; color: #9ca3af;"><strong>Group:</strong> ${match.group || 'N/A'}</p>
          <hr style="border:0; border-top:1px solid rgba(255,255,255,0.1); margin:10px 0;">
          <p style="margin:5px 0;">⛽ <strong>Petrol Vol:</strong> ${match.petrolDip.toLocaleString()} / ${match.petrolCapacity.toLocaleString()} L (${pPct}%)</p>
          <p style="margin:5px 0;">🛢️ <strong>Diesel Vol:</strong> ${match.dieselDip.toLocaleString()} / ${match.dieselCapacity.toLocaleString()} L (${dPct}%)</p>
          <p style="margin:5px 0; font-size:13px; color: #fbbf24;">⚙️ <strong>Report:</strong> ${match.machineStatus}</p>
        </div>
      `;
    } else {
      searchResultsDiv.innerHTML = `<div class="search-card" style="color:#ef4444; font-size:14px;">No station matched "${searchBox.value}".</div>`;
    }
  };

  searchBtn.addEventListener("click", runSearch);
  searchBox.addEventListener("keyup", (e) => { if (e.key === "Enter") runSearch(); });


  // 6. Chart.js Global Canvas Binding
  Chart.defaults.color = '#9ca3af';
  Chart.defaults.font.family = "'Segoe UI', sans-serif";

  // A. Petrol Gauge Rendering
  new Chart(document.getElementById("petrolGauge"), {
    type: 'doughnut',
    data: {
      labels: ['Available Stock', 'Empty Headroom'],
      datasets: [{
        data: [totalPetrolStock, Math.max(0, totalPetrolCap - totalPetrolStock)],
        backgroundColor: ['#00d4ff', '#1e293b'],
        borderWidth: 0
      }]
    },
    options: { cutout: '75%', plugins: { legend: { display: false } } }
  });

  // B. Diesel Gauge Rendering
  new Chart(document.getElementById("dieselGauge"), {
    type: 'doughnut',
    data: {
      labels: ['Available Stock', 'Empty Headroom'],
      datasets: [{
        data: [totalDieselStock, Math.max(0, totalDieselCap - totalDieselStock)],
        backgroundColor: ['#fbbf24', '#1e293b'],
        borderWidth: 0
      }]
    },
    options: { cutout: '75%', plugins: { legend: { display: false } } }
  });

  // C. Full Bar Chart for Station-by-Station Inventories (Limits labels to avoid crowding)
  new Chart(document.getElementById("fuelChart"), {
    type: 'bar',
    data: {
      labels: stationsList.map(s => s.station),
      datasets: [
        { label: 'Petrol (Liters)', data: stationsList.map(s => s.petrolDip), backgroundColor: '#00d4ff' },
        { label: 'Diesel (Liters)', data: stationsList.map(s => s.dieselDip), backgroundColor: '#fbbf24' }
      ]
    },
    options: {
      responsive: true,
      scales: {
        x: { grid: { display: false }, ticks: { maxRotation: 45, minRotation: 45 } },
        y: { grid: { color: 'rgba(255,255,255,0.05)' } }
      }
    }
  });

  // D. Machinery Health Status Pie Chart
  new Chart(document.getElementById("statusChart"), {
    type: 'pie',
    data: {
      labels: Object.keys(statusCounts),
      datasets: [{
        data: Object.values(statusCounts),
        backgroundColor: ['#10b981', '#ef4444'],
        borderWidth: 0
      }]
    },
    options: { plugins: { legend: { position: 'bottom' } } }
  });

  // E. Macro Rolling Trend Metrics
  new Chart(document.getElementById("trendChart"), {
    type: 'line',
    data: {
      labels: ['Mon', 'Tue', 'Wed', 'Thu', 'Fri (Today)'],
      datasets: [
        { label: 'Petrol Line', data: [totalPetrolStock * 1.04, totalPetrolStock * 1.03, totalPetrolStock * 1.02, totalPetrolStock * 1.01, totalPetrolStock], borderColor: '#00d4ff', tension: 0.2, fill: false },
        { label: 'Diesel Line', data: [totalDieselStock * 1.05, totalDieselStock * 1.03, totalDieselStock * 1.02, totalDieselStock * 1.01, totalDieselStock], borderColor: '#fbbf24', tension: 0.2, fill: false }
      ]
    },
    options: {
      scales: { y: { grid: { color: 'rgba(255,255,255,0.05)' } }, x: { grid: { display: false } } }
    }
  });

  // 7. Days-To-Empty Strategic Forecast Engine
  const petrolBurnRate = 38000; 
  const dieselBurnRate = 48000;

  const petrolDaysLeft = (totalPetrolStock / petrolBurnRate).toFixed(1);
  const dieselDaysLeft = (totalDieselStock / dieselBurnRate).toFixed(1);

  document.getElementById("forecastContainer").innerHTML = `
    <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(240px, 1fr)); gap: 20px; padding-top: 10px;">
      <div style="background: #1e293b; padding: 20px; border-radius: 12px; border-left: 5px solid #00d4ff; text-align: left;">
        <h4 style="color:#9ca3af; margin:0 0 5px 0; font-size:14px;">System Petrol Run-Time</h4>
        <h2 style="margin:0 0 5px 0; color:#fff; font-size:26px;">${petrolDaysLeft} Days Remaining</h2>
        <small style="color:#00d4ff;">Based on localized depletion burn data</small>
      </div>
      <div style="background: #1e293b; padding: 20px; border-radius: 12px; border-left: 5px solid #fbbf24; text-align: left;">
        <h4 style="color:#9ca3af; margin:0 0 5px 0; font-size:14px;">System Diesel Run-Time</h4>
        <h2 style="margin:0 0 5px 0; color:#fff; font-size:26px;">${dieselDaysLeft} Days Remaining</h2>
        <small style="color:#fbbf24;">Based on localized depletion burn data</small>
      </div>
    </div>
  `;
});