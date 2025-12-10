const geoJsonUrlDefault = "data/uk_regions.geojson";
const dataSourceUrl = "data/dataSource.json"; // siapkan file ini di folder data
const excelSources = ["data/Level_1.xlsx", "data/Level_2.xlsx"]; // data XLSX jika JSON tidak ada

const defaultData = {
  categories: [
    { label: "Physical activity", value: 12.3 },
    { label: "Cleaner air", value: 10.8 },
    { label: "Lower chronic disease", value: 6.5 },
    { label: "Reduced cold risk", value: 4.2 },
    { label: "Warmer homes (heat)", value: 3.1 }
  ],
  scatterHealthAir: Array.from({ length: 120 }, () => ({
    x: Math.random() * 100,
    y: Math.random() * 100,
    r: 4 + Math.random() * 3
  })),
  mapGeoJson: geoJsonUrlDefault,
  actionsBubble: [
    { action: "Active travel", benefit: 9, risk: 2, size: 15 },
    { action: "Cleaner air", benefit: 8, risk: 1, size: 12 },
    { action: "Diet change", benefit: 7, risk: 2.5, size: 10 },
    { action: "Heat homes", benefit: 5, risk: 1.5, size: 8 }
  ],
  costBenefit: [
    { label: "Physical activity", benefit: 12.3, cost: 4.0 },
    { label: "Cleaner air", benefit: 10.8, cost: 3.5 },
    { label: "Noise reduction", benefit: 4.8, cost: 2.0 },
    { label: "Heat homes", benefit: 3.1, cost: 1.8 }
  ],
  yearlyGains: [
    { year: 2025, cumulative: 0.5 },
    { year: 2030, cumulative: 2.5 },
    { year: 2035, cumulative: 5.5 },
    { year: 2040, cumulative: 9.0 },
    { year: 2045, cumulative: 13.5 },
    { year: 2050, cumulative: 20.0 }
  ],
  compounding: [
    { year: 2025, cumulative: 0.3 },
    { year: 2030, cumulative: 1.8 },
    { year: 2035, cumulative: 4.5 },
    { year: 2040, cumulative: 8.5 },
    { year: 2045, cumulative: 14.0 },
    { year: 2050, cumulative: 22.0 }
  ],
  qualityLife: [
    { name: "Physical activity", value: 12.3, air: 10.8, noise: 4.8 },
    { name: "Cleaner air", value: 10.8, air: 10.8, noise: 4.8 },
    { name: "Noise reduction", value: 4.8, air: 4.0, noise: 4.8 },
    { name: "Heat homes", value: 3.1, air: 2.0, noise: 1.5 }
  ]
};

async function loadData() {
  // 1) Coba JSON utama
  try {
    const res = await fetch(dataSourceUrl);
    if (!res.ok) throw new Error(`Gagal load ${dataSourceUrl}: ${res.status}`);
    const json = await res.json();
    return {
      ...json,
      mapGeoJson: json.mapGeoJson || geoJsonUrlDefault
    };
  } catch (err) {
    console.warn("JSON tidak tersedia, coba XLSX:", err);
  }

  // 2) Coba baca dari XLSX (Level_1.xlsx / Level_2.xlsx)
  try {
    const excelData = await loadFromExcel();
    if (excelData) return excelData;
  } catch (err) {
    console.warn("Gagal load XLSX, fallback ke defaultData:", err);
  }

  // 3) Fallback ke data bawaan
  console.error("Fallback ke defaultData");
  return defaultData;
}

async function loadFromExcel() {
  if (typeof XLSX === "undefined") throw new Error("XLSX lib belum ter-load");

  const merged = { ...defaultData };

  for (const src of excelSources) {
    try {
      const buf = await fetch(src).then(r => {
        if (!r.ok) throw new Error(`HTTP ${r.status}`);
        return r.arrayBuffer();
      });
      const wb = XLSX.read(buf, { type: "array" });
      const sheetName = wb.SheetNames[0];
      if (!sheetName) continue;
      const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: null });
      applyRows(rows, merged);
    } catch (err) {
      console.warn(`Lewati ${src}:`, err);
    }
  }

  return merged;
}

function applyRows(rows, target) {
  if (!rows || !rows.length) return;

  const pick = (predicate) => rows.filter(predicate);

  const categories = pick(r => hasKeys(r, ["label", "value"]));
  if (categories.length) target.categories = categories.map(r => ({
    label: String(r.label),
    value: num(r.value)
  }));

  const scatter = pick(r => hasKeys(r, ["x", "y"]));
  if (scatter.length) target.scatterHealthAir = scatter.map(r => ({
    x: num(r.x),
    y: num(r.y),
    r: num(r.r ?? 5)
  }));

  const actions = pick(r => hasKeys(r, ["action", "benefit", "risk"]));
  if (actions.length) target.actionsBubble = actions.map(r => ({
    action: String(r.action),
    benefit: num(r.benefit),
    risk: num(r.risk),
    size: num(r.size ?? 10)
  }));

  const costBenefit = pick(r => hasKeys(r, ["label", "benefit", "cost"]));
  if (costBenefit.length) target.costBenefit = costBenefit.map(r => ({
    label: String(r.label),
    benefit: num(r.benefit),
    cost: num(r.cost)
  }));

  const yearly = pick(r => hasKeys(r, ["year", "cumulative"]));
  if (yearly.length) target.yearlyGains = yearly.map(r => ({
    year: num(r.year),
    cumulative: num(r.cumulative)
  }));

  const compounding = pick(r => hasKeys(r, ["year", "cumulative_compounding"]));
  if (compounding.length) target.compounding = compounding.map(r => ({
    year: num(r.year),
    cumulative: num(r.cumulative_compounding)
  }));

  const quality = pick(r => hasKeys(r, ["name", "value", "air", "noise"]));
  if (quality.length) target.qualityLife = quality.map(r => ({
    name: String(r.name),
    value: num(r.value),
    air: num(r.air),
    noise: num(r.noise)
  }));

  const mapRegions = pick(r => hasKeys(r, ["name", "value"]));
  if (mapRegions.length) target.mapRegions = mapRegions.map(r => ({
    name: String(r.name),
    value: num(r.value)
  }));

  if (rows[0]?.mapGeoJson) {
    target.mapGeoJson = String(rows[0].mapGeoJson);
  }

  // Kolom baru: physical_activity, air_quality, diet_change
  const paDerived = derivePhysicalAirDiet(rows);
  if (paDerived) {
    if (paDerived.categories) target.categories = paDerived.categories;
    if (paDerived.scatter) target.scatterHealthAir = paDerived.scatter;
    if (paDerived.actionsBubble) target.actionsBubble = paDerived.actionsBubble;
    if (paDerived.costBenefit) target.costBenefit = paDerived.costBenefit;
    if (paDerived.qualityLife) target.qualityLife = paDerived.qualityLife;
  }
}

function hasKeys(obj, keys) {
  return keys.every(k => obj[k] !== undefined && obj[k] !== null && obj[k] !== "");
}

function num(v) {
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
}

function derivePhysicalAirDiet(rows) {
  const cols = ["physical_activity", "air_quality", "diet_change"];
  const colLabel = {
    physical_activity: "Physical activity",
    air_quality: "Cleaner air",
    diet_change: "Diet change"
  };

  // cek apakah ada minimal satu kolom yang terisi
  const hasAny = rows.some(r => cols.some(c => r[c] !== undefined && r[c] !== null && r[c] !== ""));
  if (!hasAny) return null;

  const valuesPerCol = {
    physical_activity: [],
    air_quality: [],
    diet_change: []
  };

  const scatter = [];

  rows.forEach(r => {
    const pa = num(r.physical_activity);
    const aq = num(r.air_quality);
    const dc = num(r.diet_change);

    if (Number.isFinite(pa)) valuesPerCol.physical_activity.push(pa);
    if (Number.isFinite(aq)) valuesPerCol.air_quality.push(aq);
    if (Number.isFinite(dc)) valuesPerCol.diet_change.push(dc);

    // scatter: gunakan physical_activity (x) vs air_quality (y)
    if (r.physical_activity !== undefined || r.air_quality !== undefined) {
      scatter.push({
        x: pa,
        y: aq,
        r: num(r.r ?? 5)
      });
    }
  });

  const avg = arr => {
    if (!arr.length) return 0;
    return arr.reduce((a, b) => a + b, 0) / arr.length;
  };

  const categories = cols
    .filter(c => valuesPerCol[c].length)
    .map(c => ({
      label: colLabel[c],
      value: avg(valuesPerCol[c])
    }));

  const actionsBubble = categories.map(c => ({
    action: c.label,
    benefit: c.value,
    risk: 1,
    size: Math.max(8, c.value)
  }));

  const costBenefit = categories.map(c => ({
    label: c.label,
    benefit: c.value,
    cost: Math.max(0.5, c.value * 0.3)
  }));

  const qualityLife = categories.map(c => ({
    name: c.label,
    value: c.value,
    air: c.label === "Cleaner air" ? c.value : c.value * 0.8,
    noise: c.value * 0.4
  }));

  return {
    categories: categories.length ? categories : null,
    scatter: scatter.length ? scatter : null,
    actionsBubble: actionsBubble.length ? actionsBubble : null,
    costBenefit: costBenefit.length ? costBenefit : null,
    qualityLife: qualityLife.length ? qualityLife : null
  };
}

// === Helpers ===
const colors = {
  primary: "#2b6cb0",
  secondary: "#48bb78",
  accent: "#ed8936",
  muted: "#718096"
};

loadData()
  .then(dataSource => {
    // Bar: categories
    new Chart(document.getElementById("barCategories"), {
      type: "bar",
      data: {
        labels: dataSource.categories.map(d => d.label),
        datasets: [{
          label: "Total Benefits (€m NPV)",
          data: dataSource.categories.map(d => d.value),
          backgroundColor: colors.primary
        }]
      },
      options: { responsive: true, scales: { x: { ticks: { autoSkip: false } } } }
    });

    // Scatter: activity vs air quality
    new Chart(document.getElementById("scatterHealthAir"), {
      type: "bubble",
      data: {
        datasets: [{
          label: "Small areas",
          data: dataSource.scatterHealthAir,
          backgroundColor: "rgba(72, 187, 120, 0.4)",
          borderColor: colors.secondary
        }]
      },
      options: {
        responsive: true,
        plugins: { legend: { display: false } },
        scales: {
          x: { title: { display: true, text: "Physical Activity Index" } },
          y: { title: { display: true, text: "Air Quality Index" } }
        }
      }
    });

    // Bubble: actions vs benefits/risks
    new Chart(document.getElementById("bubbleActions"), {
      type: "bubble",
      data: {
        datasets: dataSource.actionsBubble.map(item => ({
          label: item.action,
          data: [{ x: item.risk, y: item.benefit, r: item.size }],
          backgroundColor: "rgba(43,108,176,0.35)",
          borderColor: colors.primary
        }))
      },
      options: {
        plugins: { legend: { position: "bottom" } },
        scales: {
          x: { title: { display: true, text: "Risk (lower is better)" } },
          y: { title: { display: true, text: "Benefit (higher is better)" } }
        }
      }
    });

    // Bar: cost vs benefit
    new Chart(document.getElementById("barCostsBenefits"), {
      type: "bar",
      data: {
        labels: dataSource.costBenefit.map(d => d.label),
        datasets: [
          { label: "Benefit", data: dataSource.costBenefit.map(d => d.benefit), backgroundColor: colors.secondary },
          { label: "Cost", data: dataSource.costBenefit.map(d => d.cost), backgroundColor: colors.muted }
        ]
      },
      options: { responsive: true, plugins: { legend: { position: "bottom" } } }
    });

    // Line: yearly gains
    new Chart(document.getElementById("lineYearlyGains"), {
      type: "line",
      data: {
        labels: dataSource.yearlyGains.map(d => d.year),
        datasets: [{
          label: "Cumulative Benefits (€bn)",
          data: dataSource.yearlyGains.map(d => d.cumulative),
          borderColor: colors.primary,
          backgroundColor: "rgba(43,108,176,0.15)",
          fill: true,
          tension: 0.25
        }]
      },
      options: { responsive: true }
    });

    // Line: compounding
    new Chart(document.getElementById("lineCompounding"), {
      type: "line",
      data: {
        labels: dataSource.compounding.map(d => d.year),
        datasets: [{
          label: "Compounded Benefits (€bn)",
          data: dataSource.compounding.map(d => d.cumulative),
          borderColor: colors.accent,
          backgroundColor: "rgba(237,137,54,0.18)",
          fill: true,
          tension: 0.25
        }]
      },
      options: { responsive: true }
    });

    // Bubble: quality of life
    new Chart(document.getElementById("bubbleQualityLife"), {
      type: "bubble",
      data: {
        datasets: dataSource.qualityLife.map(item => ({
          label: item.name,
          data: [{ x: item.air, y: item.value, r: Math.max(8, item.noise * 2) }],
          backgroundColor: "rgba(72,187,120,0.35)",
          borderColor: colors.secondary
        }))
      },
      options: {
        plugins: { legend: { position: "bottom" } },
        scales: {
          x: { title: { display: true, text: "Air Quality Benefit" } },
          y: { title: { display: true, text: "Overall Benefit" } }
        }
      }
    });

    // Choropleth map using GeoJSON.
    const map = L.map("map").setView([55, -3], 5.2);
    L.tileLayer("https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png", {
      attribution: "&copy; OpenStreetMap contributors"
    }).addTo(map);

    const geoJsonUrl = dataSource.mapGeoJson || geoJsonUrlDefault;
    const valueKey = "value";

    const colorScale = (v, min, max) => {
      const t = max === min ? 1 : (v - min) / (max - min);
      const alpha = 0.3 + t * 0.6;
      return `rgba(43,108,176,${alpha})`;
    };

    fetch(geoJsonUrl)
      .then(res => res.json())
      .then(geo => {
        const values = geo.features.map(f => f.properties?.[valueKey] ?? 0);
        const min = Math.min(...values);
        const max = Math.max(...values);

        const layer = L.geoJSON(geo, {
          style: feature => {
            const v = feature.properties?.[valueKey] ?? 0;
            return {
              fillColor: colorScale(v, min, max),
              color: "#2b6cb0",
              weight: 1,
              fillOpacity: 0.6
            };
          },
          onEachFeature: (feature, layer) => {
            const name = feature.properties?.name || "Region";
            const v = feature.properties?.[valueKey] ?? 0;
            layer.bindPopup(`${name}: ${v}`);
          }
        }).addTo(map);

        if (layer.getBounds().isValid()) {
          map.fitBounds(layer.getBounds());
        }
      })
      .catch(err => console.error("GeoJSON load error:", err));
  })
  .catch(err => {
  console.error("Data load error:", err);
  alert("Gagal memuat data (JSON/XLSX); gunakan default. Lihat console.");
  });

