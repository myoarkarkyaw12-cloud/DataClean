document.addEventListener("DOMContentLoaded", function () {
    // 1. 1-to-1 Sidebar Tab -> Single Output Panel Switcher & Mobile Drawer
    const sidebar = document.getElementById("sidebar");
    const sidebarToggle = document.getElementById("sidebarToggle");
    const sideLinks = document.querySelectorAll(".side-link[data-panel]");
    const outputPanels = document.querySelectorAll(".output-panel");

    if (sidebarToggle && sidebar) {
        sidebarToggle.addEventListener("click", () => sidebar.classList.toggle("open"));
    }

    function activatePanel(panelId) {
        sideLinks.forEach((btn) => {
            btn.classList.toggle("active", btn.dataset.panel === panelId);
        });
        outputPanels.forEach((panel) => {
            panel.classList.toggle("active", panel.id === panelId);
        });
        if (panelId === "panel-visual" && typeof Chart !== "undefined") {
            window.dispatchEvent(new Event("resize"));
        }
    }

    sideLinks.forEach((btn) => {
        btn.addEventListener("click", () => {
            activatePanel(btn.dataset.panel);
            if (sidebar) sidebar.classList.remove("open");
        });
    });

    // Keep Settings tab active after saving Profile or Password
    const urlParams = new URLSearchParams(window.location.search);
    if (urlParams.get("tab") === "settings") {
        activatePanel("panel-settings");
    }

    // 2. Drag & Drop Upload + Light Up "Run" Button Only When File Is Input
    const dropZone = document.getElementById("dropZone");
    const fileInput = document.getElementById("data_file");
    const dropTitle = document.getElementById("dropTitle");
    const fileNameDisplay = document.getElementById("fileNameDisplay");
    const runBtn = document.getElementById("runBtn");

    function updateFileLabel(file) {
        const sizeKB = (file.size / 1024).toFixed(1);
        if (dropTitle) dropTitle.textContent = file.name;
        if (fileNameDisplay) fileNameDisplay.textContent = `Ready • ${sizeKB} KB • Click "Run"`;
        if (runBtn) {
            runBtn.disabled = false;
            runBtn.classList.add("is-ready");
        }
    }

    function resetFileLabel() {
        if (runBtn) {
            runBtn.disabled = true;
            runBtn.classList.remove("is-ready");
        }
    }

    if (dropZone && fileInput) {
        dropZone.addEventListener("click", () => fileInput.click());

        dropZone.addEventListener("dragover", (e) => {
            e.preventDefault();
            dropZone.classList.add("dragover");
        });

        dropZone.addEventListener("dragleave", () => {
            dropZone.classList.remove("dragover");
        });

        dropZone.addEventListener("drop", (e) => {
            e.preventDefault();
            dropZone.classList.remove("dragover");
            if (e.dataTransfer.files.length > 0) {
                fileInput.files = e.dataTransfer.files;
                updateFileLabel(e.dataTransfer.files[0]);
            }
        });

        fileInput.addEventListener("change", () => {
            if (fileInput.files.length > 0) {
                updateFileLabel(fileInput.files[0]);
            } else {
                resetFileLabel();
            }
        });
    }

    // 3. Interactive Visual Explorer (Chart.js)
    const chartCanvas = document.getElementById("analyticsChart");
    const xSelect = document.getElementById("chartXSelect");
    const ySelect = document.getElementById("chartYSelect");
    const typeSelect = document.getElementById("chartTypeSelect");

    if (chartCanvas && chartCanvas.dataset.payload && typeof Chart !== "undefined") {
        const payload = JSON.parse(chartCanvas.dataset.payload);
        let activeChart = null;

        if (xSelect && ySelect && payload.records && payload.records.length > 0) {
            const xCols = payload.cat_cols && payload.cat_cols.length ? payload.cat_cols : payload.headers;
            xCols.forEach((col) => {
                const opt = document.createElement("option");
                opt.value = col;
                opt.textContent = col.replace(/_/g, " ");
                if (col === payload.default_x) opt.selected = true;
                xSelect.appendChild(opt);
            });

            const countOpt = document.createElement("option");
            countOpt.value = "__count__";
            countOpt.textContent = "Row Count";
            ySelect.appendChild(countOpt);

            (payload.num_cols || []).forEach((col) => {
                const opt = document.createElement("option");
                opt.value = col;
                opt.textContent = `Sum of ${col.replace(/_/g, " ")}`;
                if (col === payload.default_y) opt.selected = true;
                ySelect.appendChild(opt);
            });

            function renderExplorerChart() {
                const xKey = xSelect.value;
                const yKey = ySelect.value;
                const chartType = typeSelect ? typeSelect.value : "bar";

                const grouped = {};
                payload.records.forEach((row) => {
                    const label = String(row[xKey] ?? "Unknown");
                    const addVal = yKey === "__count__" ? 1 : (parseFloat(row[yKey]) || 0);
                    grouped[label] = (grouped[label] || 0) + addVal;
                });

                const entries = Object.entries(grouped).slice(0, 12);
                const labels = entries.map(([k]) => k);
                const values = entries.map(([, v]) => Math.round(v * 100) / 100);

                const palette = [
                    "#3b82f6", "#10b981", "#06b6d4", "#6366f1",
                    "#f59e0b", "#8b5cf6", "#ec4899", "#14b8a6"
                ];

                if (activeChart) activeChart.destroy();

                activeChart = new Chart(chartCanvas, {
                    type: chartType,
                    data: {
                        labels: labels,
                        datasets: [{
                            label: yKey === "__count__" ? `Count by ${xKey}` : `${yKey} by ${xKey}`,
                            data: values,
                            backgroundColor: chartType === "line" ? "rgba(59, 130, 246, 0.25)" : palette,
                            borderColor: "#60a5fa",
                            borderWidth: 2,
                            borderRadius: chartType === "bar" ? 6 : 0,
                            tension: 0.3,
                            fill: chartType === "line"
                        }]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            legend: {
                                display: chartType === "doughnut" || chartType === "polarArea",
                                labels: { color: "#9bb3d6" }
                            }
                        },
                        scales: (chartType === "bar" || chartType === "line") ? {
                            x: { ticks: { color: "#9bb3d6" }, grid: { display: false } },
                            y: { beginAtZero: true, ticks: { color: "#9bb3d6" }, grid: { color: "rgba(125, 179, 255, 0.12)" } }
                        } : {}
                    }
                });
            }

            xSelect.addEventListener("change", renderExplorerChart);
            ySelect.addEventListener("change", renderExplorerChart);
            if (typeSelect) typeSelect.addEventListener("change", renderExplorerChart);
            renderExplorerChart();
        }
    }

    // 4. Before / After Diff Tab Switcher, Search & Pagination
    const tabBtns = document.querySelectorAll(".tab-btn");
    const cleanedView = document.getElementById("cleanedView");
    const rawView = document.getElementById("rawView");
    const searchInput = document.getElementById("tableSearchInput");
    const prevBtn = document.getElementById("prevPageBtn");
    const nextBtn = document.getElementById("nextPageBtn");
    const pageInfo = document.getElementById("tablePageInfo");
    let currentPage = 1;
    const rowsPerPage = 8;

    function updateTablePagination() {
        const activeWrapper = (rawView && rawView.style.display !== "none") ? rawView : cleanedView;
        if (!activeWrapper) return;
        const rows = Array.from(activeWrapper.querySelectorAll("tbody tr"));
        const query = searchInput ? searchInput.value.toLowerCase().trim() : "";

        const matchingRows = rows.filter((tr) => tr.textContent.toLowerCase().includes(query));
        const totalPages = Math.max(1, Math.ceil(matchingRows.length / rowsPerPage));
        if (currentPage > totalPages) currentPage = totalPages;

        rows.forEach((tr) => (tr.style.display = "none"));
        const start = (currentPage - 1) * rowsPerPage;
        matchingRows.slice(start, start + rowsPerPage).forEach((tr) => (tr.style.display = ""));

        if (pageInfo) pageInfo.textContent = `Page ${currentPage}/${totalPages}`;
    }

    tabBtns.forEach((btn) => {
        btn.addEventListener("click", () => {
            tabBtns.forEach((b) => b.classList.remove("active"));
            btn.classList.add("active");
            const target = btn.dataset.target;
            if (cleanedView) cleanedView.style.display = target === "cleanedView" ? "block" : "none";
            if (rawView) rawView.style.display = target === "rawView" ? "block" : "none";
            currentPage = 1;
            updateTablePagination();
        });
    });

    if (searchInput) {
        searchInput.addEventListener("input", () => {
            currentPage = 1;
            updateTablePagination();
        });
    }
    if (prevBtn) {
        prevBtn.addEventListener("click", () => {
            if (currentPage > 1) {
                currentPage--;
                updateTablePagination();
            }
        });
    }
    if (nextBtn) {
        nextBtn.addEventListener("click", () => {
            currentPage++;
            updateTablePagination();
        });
    }
    updateTablePagination();
});