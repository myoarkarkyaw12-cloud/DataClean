document.addEventListener("DOMContentLoaded", function () {
    // 1. Dark / Light Theme Toggle (persists in localStorage)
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

    // 2. Interactive Drag & Drop CSV Zone
    const dropZone = document.getElementById("dropZone");
    const fileInput = document.getElementById("data_file");
    const dropTitle = document.getElementById("dropTitle");
    const fileNameDisplay = document.getElementById("fileNameDisplay");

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
            }
        });

        function updateFileLabel(file) {
            const sizeKB = (file.size / 1024).toFixed(1);
            dropTitle.textContent = file.name;
            fileNameDisplay.textContent = `Ready • ${sizeKB} KB • Click "Run Cleaning Pipeline"`;
        }
    }

    // 3. Styled Chart.js Visualization
    const chartCanvas = document.getElementById("analyticsChart");
    if (chartCanvas && chartCanvas.dataset.chart) {
        const chartPayload = JSON.parse(chartCanvas.dataset.chart);

        if (chartPayload.labels && chartPayload.labels.length > 0) {
            const ctx = chartCanvas.getContext("2d");
            const gradient = ctx.createLinearGradient(0, 0, 0, 280);
            gradient.addColorStop(0, "rgba(99, 102, 241, 0.95)");
            gradient.addColorStop(1, "rgba(139, 92, 246, 0.35)");

            new Chart(chartCanvas, {
                type: "bar",
                data: {
                    labels: chartPayload.labels,
                    datasets: [{
                        label: chartPayload.label_title,
                        data: chartPayload.values,
                        backgroundColor: gradient,
                        borderColor: "#818cf8",
                        borderWidth: 1,
                        borderRadius: 8,
                        maxBarThickness: 46
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: {
                        legend: {
                            display: true,
                            labels: {
                                color: "#94a3b8",
                                font: { family: "Inter", weight: "600", size: 12 }
                            }
                        },
                        tooltip: {
                            backgroundColor: "#0f172a",
                            titleColor: "#f8fafc",
                            bodyColor: "#e2e8f0",
                            borderColor: "#334155",
                            borderWidth: 1,
                            padding: 10,
                            cornerRadius: 8
                        }
                    },
                    scales: {
                        x: {
                            grid: { display: false },
                            ticks: { color: "#94a3b8", font: { family: "Inter", size: 12 } }
                        },
                        y: {
                            beginAtZero: true,
                            border: { display: false },
                            grid: { color: "rgba(148, 163, 184, 0.12)" },
                            ticks: { color: "#94a3b8", font: { family: "JetBrains Mono", size: 11 } }
                        }
                    }
                }
            });
        }
    }
});