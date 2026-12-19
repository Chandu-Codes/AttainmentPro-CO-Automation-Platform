/**
 * AttainmentPro Client-Side Application Logic
 * Clean Google-inspired enterprise interactions, charts, file handling & live search
 */

document.addEventListener('DOMContentLoaded', () => {
    // ---------------------------------------------------------------
    // 1. Mobile Sidebar Toggle
    // ---------------------------------------------------------------
    const mobileMenuBtn = document.getElementById('btnMobileMenu');
    const sidebar = document.querySelector('.sidebar');
    if (mobileMenuBtn && sidebar) {
        mobileMenuBtn.addEventListener('click', () => {
            sidebar.classList.toggle('open');
        });

        // Close when clicking outside on mobile
        document.addEventListener('click', (e) => {
            if (sidebar.classList.contains('open') && !sidebar.contains(e.target) && !mobileMenuBtn.contains(e.target)) {
                sidebar.classList.remove('open');
            }
        });
    }

    // ---------------------------------------------------------------
    // 2. Drag & Drop File Upload Handler (workflow_upload.html)
    // ---------------------------------------------------------------
    const dropzone = document.getElementById('uploadDropzone');
    const fileInput = document.getElementById('excelFileInput');
    const previewCard = document.getElementById('filePreviewCard');
    const previewName = document.getElementById('previewFileName');
    const previewSize = document.getElementById('previewFileSize');
    const btnRemoveFile = document.getElementById('btnRemoveFile');
    const submitBtn = document.getElementById('btnSubmitWorkflow');

    if (dropzone && fileInput) {
        // Click dropzone to open file dialog
        dropzone.addEventListener('click', () => {
            fileInput.click();
        });

        // Drag over effects
        ['dragenter', 'dragover'].forEach(eventName => {
            dropzone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropzone.classList.add('dragover');
            }, false);
        });

        ['dragleave', 'drop'].forEach(eventName => {
            dropzone.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                dropzone.classList.remove('dragover');
            }, false);
        });

        // File dropped
        dropzone.addEventListener('drop', (e) => {
            const dt = e.dataTransfer;
            const files = dt.files;
            if (files.length > 0) {
                fileInput.files = files;
                updateFilePreview(files[0]);
            }
        });

        // File selected via input
        fileInput.addEventListener('change', () => {
            if (fileInput.files.length > 0) {
                updateFilePreview(fileInput.files[0]);
            }
        });

        if (btnRemoveFile) {
            btnRemoveFile.addEventListener('click', (e) => {
                e.stopPropagation();
                fileInput.value = '';
                if (previewCard) previewCard.classList.remove('show');
                if (dropzone) dropzone.style.display = 'block';
                if (submitBtn) submitBtn.disabled = true;
            });
        }
    }

    function updateFilePreview(file) {
        if (!file) return;
        const fileName = file.name.toLowerCase();
        if (fileName.endsWith('.xls')) {
            alert("Legacy binary '.xls' format is not supported directly. Please Save As '.xlsx' in Excel and upload again.");
            if (fileInput) fileInput.value = '';
            return;
        }
        if (!fileName.endsWith('.xlsx')) {
            alert('Please select a valid Microsoft Excel (.xlsx) workbook.');
            if (fileInput) fileInput.value = '';
            return;
        }

        if (previewName) previewName.textContent = file.name;
        if (previewSize) {
            const sizeKb = (file.size / 1024).toFixed(1);
            const sizeMb = (file.size / (1024 * 1024)).toFixed(2);
            previewSize.textContent = file.size > 1048576 ? `${sizeMb} MB` : `${sizeKb} KB`;
        }

        if (previewCard) previewCard.classList.add('show');
        if (dropzone) dropzone.style.display = 'none';
        if (submitBtn) submitBtn.disabled = false;
    }

    // ---------------------------------------------------------------
    // 3. Mode Selection Interaction (select_mode.html)
    // ---------------------------------------------------------------
    const modeCards = document.querySelectorAll('.mode-selection-card[data-mode]');
    if (modeCards.length > 0) {
        modeCards.forEach(card => {
            card.addEventListener('click', (e) => {
                const targetUrl = card.getAttribute('href');
                if (targetUrl) {
                    // Navigate directly to the selected mode workflow
                    window.location.href = targetUrl;
                    return;
                }
                modeCards.forEach(c => c.classList.remove('selected'));
                card.classList.add('selected');
                const selectedMode = card.getAttribute('data-mode');

                const hiddenInput = document.getElementById('selectedModeInput');
                if (hiddenInput) hiddenInput.value = selectedMode;

                const continueBtn = document.getElementById('btnContinueMode');
                if (continueBtn) {
                    continueBtn.removeAttribute('disabled');
                    continueBtn.classList.remove('opacity-50');
                }
            });
        });
    }

    // ---------------------------------------------------------------
    // 4. Stepped Processing Animation (workflow_process.html)
    // ---------------------------------------------------------------
    const processingBox = document.getElementById('processingWorkflowBox');
    if (processingBox) {
        const steps = document.querySelectorAll('.processing-step-card');
        let currentStep = 0;

        function advanceStep() {
            if (currentStep < steps.length) {
                if (currentStep > 0) {
                    steps[currentStep - 1].classList.remove('active');
                    steps[currentStep - 1].classList.add('completed');
                    const indicator = steps[currentStep - 1].querySelector('.step-indicator-icon');
                    if (indicator) {
                        indicator.innerHTML = '<i class="fa-solid fa-check text-success"></i>';
                    }
                }
                steps[currentStep].classList.add('active');
                const activeIndicator = steps[currentStep].querySelector('.step-indicator-icon');
                if (activeIndicator) {
                    activeIndicator.innerHTML = '<i class="fa-solid fa-spinner fa-spin text-primary"></i>';
                }
                currentStep++;
                setTimeout(advanceStep, 600);
            } else {
                // Submit calculation trigger form
                const triggerForm = document.getElementById('triggerCalculationForm');
                if (triggerForm) {
                    triggerForm.submit();
                }
            }
        }
        setTimeout(advanceStep, 400);
    }

    // ---------------------------------------------------------------
    // 5. Results Chart.js Visualizations (Light Theme)
    // ---------------------------------------------------------------
    const coChartCanvas = document.getElementById('coAttainmentBarChart');
    if (coChartCanvas && window.Chart && window.coChartLabels && window.coChartValues) {
        new Chart(coChartCanvas, {
            type: 'bar',
            data: {
                labels: window.coChartLabels,
                datasets: [{
                    label: 'Attainment Level (Target: 3.0)',
                    data: window.coChartValues,
                    backgroundColor: [
                        'rgba(26, 115, 232, 0.85)',
                        'rgba(5, 150, 105, 0.85)',
                        'rgba(124, 58, 237, 0.85)',
                        'rgba(217, 119, 6, 0.85)',
                        'rgba(225, 29, 72, 0.85)'
                    ],
                    borderColor: [
                        '#1a73e8',
                        '#059669',
                        '#7c3aed',
                        '#d97706',
                        '#e11d48'
                    ],
                    borderWidth: 1.5,
                    borderRadius: 8,
                    maxBarThickness: 48
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        labels: {
                            color: '#475569',
                            font: { family: 'Inter', size: 12, weight: 600 }
                        }
                    },
                    tooltip: {
                        backgroundColor: '#0f172a',
                        titleColor: '#ffffff',
                        bodyColor: '#f1f5f9',
                        borderColor: '#e2e8f0',
                        borderWidth: 1,
                        padding: 12,
                        cornerRadius: 8,
                        titleFont: { family: 'Inter', size: 13, weight: 700 },
                        bodyFont: { family: 'Inter', size: 12 }
                    }
                },
                scales: {
                    y: {
                        beginAtZero: true,
                        max: 3.0,
                        ticks: {
                            color: '#64748b',
                            stepSize: 0.5,
                            font: { family: 'Inter', size: 11 }
                        },
                        grid: {
                            color: '#f1f5f9',
                            drawBorder: false
                        }
                    },
                    x: {
                        ticks: {
                            color: '#1e293b',
                            font: { family: 'Inter', size: 12, weight: 600 }
                        },
                        grid: { display: false }
                    }
                }
            }
        });
    }

    const coRadarCanvas = document.getElementById('coAttainmentRadarChart');
    if (coRadarCanvas && window.Chart && window.coChartLabels && window.coChartValues) {
        new Chart(coRadarCanvas, {
            type: 'radar',
            data: {
                labels: window.coChartLabels,
                datasets: [{
                    label: 'CO Attainment Score',
                    data: window.coChartValues,
                    backgroundColor: 'rgba(26, 115, 232, 0.15)',
                    borderColor: '#1a73e8',
                    pointBackgroundColor: '#1a73e8',
                    pointBorderColor: '#ffffff',
                    pointHoverBackgroundColor: '#ffffff',
                    pointHoverBorderColor: '#1a73e8',
                    pointBorderWidth: 2,
                    pointRadius: 4,
                    borderWidth: 2.5
                }]
            },
            options: {
                responsive: true,
                maintainAspectRatio: false,
                plugins: {
                    legend: {
                        labels: {
                            color: '#475569',
                            font: { family: 'Inter', size: 12, weight: 600 }
                        }
                    }
                },
                scales: {
                    r: {
                        angleLines: { color: '#e2e8f0' },
                        grid: { color: '#f1f5f9' },
                        pointLabels: {
                            color: '#1e293b',
                            font: { family: 'Inter', size: 12, weight: 700 }
                        },
                        ticks: {
                            backdropColor: 'transparent',
                            color: '#94a3b8',
                            stepSize: 1.0,
                            max: 3.0,
                            font: { family: 'Inter', size: 10 }
                        }
                    }
                }
            }
        });
    }

    // ---------------------------------------------------------------
    // 6. Global Search Filter
    // ---------------------------------------------------------------
    const globalSearch = document.getElementById('globalSearchInput');
    const tableRows = document.querySelectorAll('.table-google tbody tr');

    if (globalSearch && tableRows.length > 0) {
        globalSearch.addEventListener('input', (e) => {
            const query = e.target.value.toLowerCase().trim();
            tableRows.forEach(row => {
                const text = row.textContent.toLowerCase();
                if (text.includes(query)) {
                    row.style.display = '';
                } else {
                    row.style.display = 'none';
                }
            });
        });
    }

    // ---------------------------------------------------------------
    // 7. Password Visibility Toggle
    // ---------------------------------------------------------------
    document.querySelectorAll('.password-toggle-btn').forEach(btn => {
        btn.addEventListener('click', (e) => {
            e.preventDefault();
            const group = btn.closest('.password-input-group');
            if (!group) return;
            const input = group.querySelector('input');
            const icon = btn.querySelector('i');
            if (!input || !icon) return;

            if (input.type === 'password') {
                input.type = 'text';
                icon.className = 'fa-regular fa-eye-slash';
                btn.setAttribute('aria-label', 'Hide password');
                btn.setAttribute('title', 'Hide password');
            } else {
                input.type = 'password';
                icon.className = 'fa-regular fa-eye';
                btn.setAttribute('aria-label', 'Show password');
                btn.setAttribute('title', 'Show password');
            }
        });
    });

    // ---------------------------------------------------------------
    // 8. Theme Toggle (Light / Dark Mode)
    // ---------------------------------------------------------------
    const themeBtn = document.querySelector('.theme-toggle-btn');
    const savedTheme = localStorage.getItem('attainmentpro_theme') || 'light';
    if (savedTheme === 'dark') {
        document.documentElement.setAttribute('data-theme', 'dark');
    }
    function syncThemeIcon() {
        if (!themeBtn) return;
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        const icon = themeBtn.querySelector('i');
        if (icon) {
            icon.className = isDark ? 'fa-solid fa-moon' : 'fa-regular fa-sun';
        }
        themeBtn.setAttribute('title', isDark ? 'Dark Mode Active (Click for Light)' : 'Light Mode Active (Click for Dark)');
    }
    syncThemeIcon();
    if (themeBtn) {
        themeBtn.addEventListener('click', () => {
            const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
            const nextTheme = isDark ? 'light' : 'dark';
            document.documentElement.setAttribute('data-theme', nextTheme);
            localStorage.setItem('attainmentpro_theme', nextTheme);
            syncThemeIcon();
        });
    }
});
