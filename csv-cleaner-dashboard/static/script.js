document.addEventListener("DOMContentLoaded", function () {
    // 1. Dark / Light Mode Toggle
    // Sidebar active link & mobile drawer toggle
    const sidebar = document.getElementById("sidebar");
    const sidebarToggle = document.getElementById("sidebarToggle");
    const sideLinks = document.querySelectorAll(".side-link");

    if (sidebarToggle && sidebar) {
        sidebarToggle.addEventListener("click", () => {
            sidebar.classList.toggle("open");
        });
    }

    sideLinks.forEach((link) => {
        link.addEventListener("click", () => {
            sideLinks.forEach((l) => l.classList.remove("active"));
            link.classList.add("active");
            if (sidebar) sidebar.classList.remove("open");
        });
    });
    const htmlEl = document.documentElement;
    const themeToggle = document.getElementById("themeToggle");
    const themeIcon = document.getElementById("themeIcon");
    const savedTheme = localStorage.getItem("datapulse_theme") || "dark";

    htmlEl.setAttribute("data-theme", savedTheme);
    if (themeIcon) themeIcon.textContent = savedTheme === "dark" ? "☀️" : "🌙";

    if (themeToggle) {
        themeToggle.addEventListener("click", () => {
            const nextTheme = htmlEl.getAttribute("data-theme") === "dark" ? "light" : "dark";
            htmlEl.setAttribute("data-theme", nextTheme);
            localStorage.setItem("datapulse_theme", nextTheme);
            themeIcon.textContent = nextTheme === "dark" ? "☀️" : "🌙";
        });
    }

    // 2. Drag & Drop Upload + Sample Dataset Trigger
    const uploadForm = document.getElementById("uploadForm");
    const dropZone = document.getElementById("dropZone");
    const fileInput = document.getElementById("data_file");
    const dropTitle = document.getElementById("dropTitle");
    const fileNameDisplay = document.getElementById("fileNameDisplay");
    const sampleBtn = document.getElementById("sampleBtn");
    const useSampleInput = document.getElementById("useSampleInput");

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
                useSampleInput.value = "0";
                updateFileLabel(e.dataTransfer.files[0]);
            }
        });

        fileInput.addEventListener("change", () => {
            if (fileInput.files.length > 0) {
                useSampleInput.value = "0";
                updateFileLabel(fileInput.files[0]);
            }
        });

        function updateFileLabel(file) {
            const sizeKB = (file.size / 1024).toFixed(1);
            dropTitle.textContent = file.name;
            fileNameDisplay.textContent = `Ready • ${sizeKB} KB • Click "Run Cleaning Pipeline"`;
        }
    }

    if (sampleBtn && uploadForm && useSampleInput) {
        sampleBtn.addEventListener("click", () => {
            useSampleInput.value = "1";
            uploadForm.submit();
        });
    }

    // 3. Before & After Comparison Tabs + Searchable Paginated Data Table
    let activeTableId = "cleanedDataTable";
    let currentPage = 1;
    const rowsPerPage = 8;

    const searchInput = document.getElementById("tableSearchInput");
    const prevBtn = document.getElementById("prevPageBtn");
    const nextBtn = document.getElementById("nextPageBtn");
    const pageInfo = document.getElementById("tablePageInfo");
    const tabBtns = document.querySelectorAll(".tab-btn");

    function updateTablePagination() {
        const table = document.getElementById(activeTableId);
        if (!table) return;

        const query = (searchInput ? searchInput.value : "").toLowerCase().trim();
        const allRows = Array.from(table.querySelectorAll("tbody tr"));

        const matchedRows = allRows.filter((tr) =>
            tr.textContent.toLowerCase().includes(query)
        );

        const totalPages = Math.max(1, Math.ceil(matchedRows.length / rowsPerPage));
        if (currentPage > totalPages) currentPage = totalPages;

        const startIdx = (currentPage - 1) * rowsPerPage;
        const endIdx = startIdx + rowsPerPage;

        allRows.forEach((tr) => (tr.style.display = "none"));
        matchedRows.slice(startIdx, endIdx).forEach((tr) => (tr.style.display = ""));

        if (pageInfo) pageInfo.textContent = `Page ${currentPage}/${totalPages}`;
        if (prevBtn) prevBtn.disabled = currentPage <= 1;
        if (nextBtn) nextBtn.disabled = currentPage >= totalPages;
    }

    if (tabBtns.length > 0) {
        tabBtns.forEach((btn) => {
            btn.addEventListener("click", () => {
                tabBtns.forEach((b) => b.classList.remove("active"));
                btn.classList.add("active");
                const target = btn.dataset.target;
                document.getElementById("cleanedView").style.display = target === "cleanedView" ? "block" : "none";
                document.getElementById("rawView").style.display = target === "rawView" ? "block" : "none";
                activeTableId = target === "cleanedView" ? "cleanedDataTable" : "rawDataTable";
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
    }

    // 4. Advanced Data Visualization (Chart.js Multi-Axis & Chart Type Explorer)
    const chartCanvas = document.getElementById("analyticsChart");
    const xSelect = document.getElementById("chartXSelect");
    const ySelect = document.getElementById("chartYSelect");
    const typeSelect = document.getElementById("chartTypeSelect");
    let chartInstance = null;

    if (chartCanvas && chartCanvas.dataset.payload) {
        const payload = JSON.parse(chartCanvas.dataset.payload);

        payload.cat_cols.forEach((col) => {
            const opt = document.createElement("option");
            opt.value = col;
            opt.textContent = `Group By: ${col}`;
            if (col === payload.default_x) opt.selected = true;
            xSelect.appendChild(opt);
        });

        payload.num_cols.forEach((col) => {
            const opt = document.createElement("option");
            opt.value = col;
            opt.textContent = `Metric: Sum of ${col}`;
            if (col === payload.default_y) opt.selected = true;
            ySelect.appendChild(opt);
        });
        const countOpt = document.createElement("option");
        countOpt.value = "__count__";
        countOpt.textContent = "Metric: Record Count";
        if (payload.default_y === "__count__") countOpt.selected = true;
        ySelect.appendChild(countOpt);

        function renderChart() {
            const xCol = xSelect.value;
            const yCol = ySelect.value;
            const chartType = typeSelect.value;

            const totals = {};
            payload.records.forEach((row) => {
                const key = String(row[xCol] ?? "Unknown");
                const val = yCol === "__count__" ? 1 : (parseFloat(row[yCol]) || 0);
                totals[key] = (totals[key] || 0) + val;
            });

            const entries = Object.entries(totals).slice(0, 12);
            const labels = entries.map(([k]) => k);
            const values = entries.map(([, v]) => Math.round(v * 100) / 100);
            const metricLabel = yCol === "__count__"
                ? `Record Count by ${xCol}`
                : `Total ${yCol} by ${xCol}`;

            if (chartInstance) chartInstance.destroy();

            const palette = [
                "#6366f1", "#8b5cf6", "#10b981", "#06b6d4",
                "#f59e0b", "#ec4899", "#3b82f6", "#14b8a6"
            ];
            const isRadial = chartType === "doughnut" || chartType === "polarArea";

            chartInstance = new Chart(chartCanvas, {
                type: chartType,
                data: {
                    labels: labels,
                    datasets: [{
                        label: metricLabel,
                        data: values,
                        backgroundColor: isRadial ? palette : "rgba(99, 102, 241, 0.85)",
                        borderColor: isRadial ? "#111827" : "#818cf8",
                        borderWidth: chartType === "line" ? 2.5 : 1,
                        borderRadius: chartType === "bar" ? 8 : 0,
                        tension: 0.35,
                        fill: chartType === "line"
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: {
                            display: true,
                            labels: { color: "#94a3b8", font: { family: "Inter", size: 12 } }
                        }
                    },
                    scales: isRadial ? {} : {
                        x: {
                            grid: { display: false },
                            ticks: { color: "#94a3b8", font: { family: "Inter", size: 12 } }
                        },
                        y: {
                            beginAtZero: true,
                            grid: { color: "rgba(148, 163, 184, 0.12)" },
                            ticks: { color: "#94a3b8", font: { family: "JetBrains Mono", size: 11 } }
                        }
                    }
                }
            });
        }

        xSelect.addEventListener("change", renderChart);
        ySelect.addEventListener("change", renderChart);
        typeSelect.addEventListener("change", renderChart);
        renderChart();
    }
});