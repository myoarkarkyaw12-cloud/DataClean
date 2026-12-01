document.addEventListener("DOMContentLoaded", function () {
    // 1. 1-to-1 Sidebar Navigation
    const sideLinks = document.querySelectorAll(".side-link[data-panel]");
    const panels = document.querySelectorAll(".output-panel");

    function activatePanel(panelId) {
        sideLinks.forEach((btn) => {
            btn.classList.toggle("active", btn.dataset.panel === panelId);
        });
        panels.forEach((panel) => {
            panel.classList.toggle("active", panel.id === panelId);
        });
    }

    sideLinks.forEach((btn) => {
        btn.addEventListener("click", () => activatePanel(btn.dataset.panel));
    });

    document.querySelectorAll(".jump-upload-btn").forEach((btn) => {
        btn.addEventListener("click", () => activatePanel("panel-upload"));
    });

    // 2. Drag & Drop File Upload
    const dropZone = document.getElementById("dropZone");
    const fileInput = document.getElementById("data_file");
    const dropTitle = document.getElementById("dropTitle");
    const fileNameDisplay = document.getElementById("fileNameDisplay");
    const runBtn = document.getElementById("runBtn");

    if (dropZone && fileInput) {
        dropZone.addEventListener("click", () => fileInput.click());

        dropZone.addEventListener("dragover", (e) => {
            e.preventDefault();
            dropZone.classList.add("dragover");
        });

        dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragover"));

        dropZone.addEventListener("drop", (e) => {
            e.preventDefault();
            dropZone.classList.remove("dragover");
            if (e.dataTransfer.files.length > 0) {
                fileInput.files = e.dataTransfer.files;
                handleFileSelection(e.dataTransfer.files[0]);
            }
        });

        fileInput.addEventListener("change", () => {
            if (fileInput.files.length > 0) {
                handleFileSelection(fileInput.files[0]);
            }
        });

        function handleFileSelection(file) {
            const sizeKB = (file.size / 1024).toFixed(1);
            dropTitle.textContent = file.name;
            fileNameDisplay.textContent = `Selected • ${sizeKB} KB • Ready to clean`;
            if (runBtn) runBtn.disabled = false;
        }
    }

    // 3. Top KPI Mini Sparklines
    function renderSparkline(canvasId, dataPoints, activeColor, mutedColor) {
        const el = document.getElementById(canvasId);
        if (!el) return;
        new Chart(el, {
            type: "bar",
            data: {
                labels: dataPoints.map((_, i) => i + 1),
                datasets: [{
                    data: dataPoints,
                    backgroundColor: dataPoints.map((_, idx) =>
                        idx === dataPoints.length - 1 ? activeColor : mutedColor
                    ),
                    borderRadius: 3,
                    barPercentage: 0.65
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: { legend: { display: false }, tooltip: { enabled: false } },
                scales: {
                    x: { display: false },
                    y: { display: false, beginAtZero: true }
                }
            }
        });
    }

    renderSparkline("sparkChart1", [14, 18, 12, 22, 26], "#5B5BD6", "#E2E8F0");
    renderSparkline("sparkChart2", [16, 14, 21, 24, 29], "#F49B9B", "#FDECEC");
    renderSparkline("sparkChart3", [12, 19, 15, 25, 22], "#F5B971", "#FEF3C7");

    // 4. Main Pastel Teal Bar Chart + Row Range Pills
    const chartCanvas = document.getElementById("analyticsChart");
    const xSelect = document.getElementById("chartXSelect");
    const ySelect = document.getElementById("chartYSelect");
    const typeSelect = document.getElementById("chartTypeSelect");
    const rangeBtns = document.querySelectorAll(".seg-btn[data-range]");
    let mainChart = null;
    let activeBarLimit = 11;

    if (chartCanvas && chartCanvas.dataset.payload) {
        const payload = JSON.parse(chartCanvas.dataset.payload);
        const catCols = payload.categorical_columns || [];
        const numCols = payload.numeric_columns || [];
        const rows = payload.rows || [];

        if (xSelect && ySelect && catCols.length && numCols.length) {
            catCols.forEach((col) => xSelect.add(new Option(col, col)));
            numCols.forEach((col) => ySelect.add(new Option(col, col)));

            function updateMainChart() {
                const xKey = xSelect.value;
                const yKey = ySelect.value;
                const chartType = typeSelect ? typeSelect.value : "bar";
                const totals = {};

                rows.forEach((r) => {
                    const label = String(r[xKey] ?? "Unknown");
                    const val = parseFloat(r[yKey]) || 0;
                    totals[label] = (totals[label] || 0) + val;
                });

                const entries = Object.entries(totals).slice(0, activeBarLimit);
                const labels = entries.map(([k]) => k);
                const values = entries.map(([, v]) => Math.round(v * 100) / 100);
                const peakIdx = values.indexOf(Math.max(...values));

                if (mainChart) mainChart.destroy();
                mainChart = new Chart(chartCanvas, {
                    type: chartType,
                    data: {
                        labels: labels,
                        datasets: [{
                            label: `${yKey} by ${xKey}`,
                            data: values,
                            backgroundColor: labels.map((_, idx) =>
                                idx === peakIdx ? "#5BB5B0" : "#C6ECEA"
                            ),
                            hoverBackgroundColor: "#5BB5B0",
                            borderColor: "#5BB5B0",
                            borderRadius: 6,
                            maxBarThickness: 18
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            legend: { display: false },
                            tooltip: {
                                backgroundColor: "#FFFFFF",
                                titleColor: "#1E293B",
                                bodyColor: "#5B5BD6",
                                borderColor: "#E2E8F0",
                                borderWidth: 1,
                                padding: 10,
                                cornerRadius: 8
                            }
                        },
                        scales: {
                            x: {
                                grid: { display: false },
                                ticks: { color: "#94A3B8", font: { size: 11 } }
                            },
                            y: {
                                beginAtZero: true,
                                border: { display: false },
                                grid: { color: "#F1F5F9" },
                                ticks: { color: "#94A3B8", font: { size: 11 } }
                            }
                        }
                    }
                });
            }

            rangeBtns.forEach((btn) => {
                btn.addEventListener("click", () => {
                    rangeBtns.forEach((b) => b.classList.remove("active"));
                    btn.classList.add("active");
                    activeBarLimit = parseInt(btn.dataset.range || "11", 10);
                    updateMainChart();
                });
            });

            xSelect.addEventListener("change", updateMainChart);
            ySelect.addEventListener("change", updateMainChart);
            if (typeSelect) typeSelect.addEventListener("change", updateMainChart);
            updateMainChart();
        }
    }

    // 5. Right Rail Thick Doughnut Chart
    const doughnutEl = document.getElementById("compositionDoughnut");
    if (doughnutEl) {
        const numCount = parseInt(doughnutEl.dataset.numeric || "2", 10);
        const textCount = parseInt(doughnutEl.dataset.text || "3", 10);

        new Chart(doughnutEl, {
            type: "doughnut",
            data: {
                labels: ["Numeric Fields", "Categorical Fields"],
                datasets: [{
                    data: [numCount, textCount],
                    backgroundColor: ["#7AC7C4", "#5B5BD6"],
                    borderWidth: 0
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                cutout: "60%",
                plugins: {
                    legend: {
                        position: "bottom",
                        labels: { color: "#64748B", boxWidth: 10, font: { size: 11 } }
                    }
                }
            }
        });
    }

    // 6. Right Rail 7-Day Pill Bar Chart
    const weeklyEl = document.getElementById("weeklyPillChart");
    if (weeklyEl) {
        new Chart(weeklyEl, {
            type: "bar",
            data: {
                labels: ["M", "T", "W", "T", "F", "S", "S"],
                datasets: [{
                    data: [12, 16, 22, 10, 18, 24, 28],
                    backgroundColor: ["#CBD5E1", "#CBD5E1", "#5B5BD6", "#CBD5E1", "#CBD5E1", "#CBD5E1", "#5B5BD6"],
                    borderRadius: 99,
                    barThickness: 5
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: { legend: { display: false }, tooltip: { enabled: false } },
                scales: {
                    x: { grid: { display: false }, border: { display: false }, ticks: { color: "#94A3B8", font: { size: 10 } } },
                    y: { display: false, beginAtZero: true }
                }
            }
        });
    }

    // 7. Before / After Diff Tabs, Search Filter & Pagination
    const tabBtns = document.querySelectorAll(".tab-btn");
    const cleanedView = document.getElementById("cleanedView");
    const rawView = document.getElementById("rawView");
    let currentViewId = "cleanedView";
    let currentPage = 1;
    const rowsPerPage = 10;

    function paginateTable() {
        const container = document.getElementById(currentViewId);
        const pageInfo = document.getElementById("tablePageInfo");
        if (!container) return;

        const searchTerm = (document.getElementById("tableSearchInput")?.value || "").toLowerCase();
        const allRows = Array.from(container.querySelectorAll("tbody tr"));
        const matchingRows = allRows.filter((tr) => tr.textContent.toLowerCase().includes(searchTerm));

        const totalPages = Math.max(1, Math.ceil(matchingRows.length / rowsPerPage));
        if (currentPage > totalPages) currentPage = totalPages;

        allRows.forEach((tr) => (tr.style.display = "none"));
        const start = (currentPage - 1) * rowsPerPage;
        matchingRows.slice(start, start + rowsPerPage).forEach((tr) => (tr.style.display = ""));

        if (pageInfo) pageInfo.textContent = `Page ${currentPage}/${totalPages}`;
    }

    tabBtns.forEach((btn) => {
        btn.addEventListener("click", () => {
            tabBtns.forEach((b) => b.classList.remove("active"));
            btn.classList.add("active");
            currentViewId = btn.dataset.target;
            currentPage = 1;
            if (cleanedView) cleanedView.style.display = currentViewId === "cleanedView" ? "block" : "none";
            if (rawView) rawView.style.display = currentViewId === "rawView" ? "block" : "none";
            paginateTable();
        });
    });

    const tableSearchInput = document.getElementById("tableSearchInput");
    const globalSearchInput = document.getElementById("globalSearchInput");

    if (tableSearchInput) {
        tableSearchInput.addEventListener("input", () => {
            currentPage = 1;
            paginateTable();
        });
    }

    if (globalSearchInput && tableSearchInput) {
        globalSearchInput.addEventListener("input", () => {
            tableSearchInput.value = globalSearchInput.value;
            currentPage = 1;
            paginateTable();
        });
    }

    const prevPageBtn = document.getElementById("prevPageBtn");
    const nextPageBtn = document.getElementById("nextPageBtn");
    if (prevPageBtn) {
        prevPageBtn.addEventListener("click", () => {
            if (currentPage > 1) {
                currentPage--;
                paginateTable();
            }
        });
    }
    if (nextPageBtn) {
        nextPageBtn.addEventListener("click", () => {
            currentPage++;
            paginateTable();
        });
    }

    paginateTable();
});