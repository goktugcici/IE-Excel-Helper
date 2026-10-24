// IE-Excel Pro v2.0 — Ana Uygulama Orchestrator (renderer/app.js)

// Global helper wrappers for backward compatibility and simplicity
window.showToast = (msg, isErr = false) => {
    if (isErr) {
        Toast.error(msg);
    } else {
        Toast.success(msg);
    }
};

window.copyText = (elementId) => {
    const el = document.getElementById(elementId);
    if (!el) return;
    const text = el.value !== undefined ? el.value : el.textContent;
    navigator.clipboard.writeText(text).then(() => {
        Toast.success(I18n.getText('toastCopied', AppState.currentLang));
    }).catch(err => {
        Toast.error("Kopyalama başarısız: " + err);
    });
};

window.translateFormula = (formulaText, toLang) => {
    return I18n.translateFormula(formulaText, toLang);
};

// High-DPI Canvas Graphic Exporter (PNG)
window.exportCanvasAsImage = (canvasId, defaultFilename = 'grafik.png') => {
    const canvas = document.getElementById(canvasId);
    if (!canvas) {
        showToast('Dışa aktarılacak grafik bulunamadı!', true);
        return;
    }

    try {
        // High-DPI export (2x scale for sharp, high-res presentation graphics)
        const exportCanvas = document.createElement('canvas');
        exportCanvas.width = canvas.width * 2;
        exportCanvas.height = canvas.height * 2;
        const ctx = exportCanvas.getContext('2d');

        // Solid background matching current theme
        const isDark = document.documentElement.getAttribute('data-theme') !== 'light';
        ctx.fillStyle = isDark ? '#111827' : '#ffffff';
        ctx.fillRect(0, 0, exportCanvas.width, exportCanvas.height);

        // Draw original canvas scaled up
        ctx.drawImage(canvas, 0, 0, exportCanvas.width, exportCanvas.height);

        // Download PNG
        const link = document.createElement('a');
        link.download = defaultFilename.endsWith('.png') ? defaultFilename : defaultFilename + '.png';
        link.href = exportCanvas.toDataURL('image/png');
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        showToast(`Grafik başarıyla indirildi: ${link.download}`);
    } catch (err) {
        showToast('Grafik indirme hatası: ' + err.message, true);
    }
};

// Global click delegation for canvas export buttons
document.addEventListener('click', (e) => {
    const btn = e.target.closest && e.target.closest('.btn-export-canvas');
    if (btn) {
        const canvasId = btn.getAttribute('data-canvas');
        const defaultName = (btn.getAttribute('data-name') || 'grafik') + '.png';
        if (canvasId) {
            window.exportCanvasAsImage(canvasId, defaultName);
        }
    }
});

// Global error handlers
window.addEventListener('error', (event) => {
    console.error('Renderer Error:', event.error || event.message);
});
window.addEventListener('unhandledrejection', (event) => {
    console.error('Unhandled Promise Rejection:', event.reason);
});

// Initialize all modules when DOM is ready
document.addEventListener('DOMContentLoaded', async () => {
    // 1. Detect Desktop Environment
    if (window.electronAPI && window.electronAPI.isDesktop) {
        AppState.isDesktop = true;
        
        // Show desktop-specific elements
        const downloadXlsxBtn = document.getElementById('btn-download-xlsx');
        if (downloadXlsxBtn) downloadXlsxBtn.classList.remove('hidden');
        
        document.querySelectorAll('.btn-import-mapped').forEach(btn => {
            btn.classList.remove('hidden');
        });
    } else {
        AppState.isDesktop = false;
        
        // Web version indicator
        const statusBadge = document.getElementById('excel-connection-status');
        if (statusBadge) statusBadge.innerHTML = "🌐 Web Sürümü";
    }

    // 2. Load preferences & apply theme
    await AppState.loadPreferences();

    // 2b. Load license status (Freemium)
    await AppState.loadLicenseStatus();

    // 3. Initialize UI elements
    initThemeSwitch();
    initLangSwitch();
    initSidebarCollapse();
    
    // 4. Initialize Modules safely (isolated try-catch per module)
    const moduleInitializers = [
        ['Router', () => typeof Router !== 'undefined' && Router.init()],
        ['Welcome', () => typeof Welcome !== 'undefined' && Welcome.init()],
        ['Toast', () => typeof Toast !== 'undefined' && Toast.init()],
        ['Simulator', () => typeof Simulator !== 'undefined' && Simulator.init()],
        ['ExcelConn', () => typeof ExcelConn !== 'undefined' && ExcelConn.init()],
        ['DataCleaner', () => typeof DataCleaner !== 'undefined' && DataCleaner.init()],
        ['ChartAdvisor', () => typeof ChartAdvisor !== 'undefined' && ChartAdvisor.init()],
        ['FormulaAudit', () => typeof FormulaAudit !== 'undefined' && FormulaAudit.init()],
        ['VLookup', () => typeof VLookup !== 'undefined' && VLookup.init()],
        ['IfBuilder', () => typeof IfBuilder !== 'undefined' && IfBuilder.init()],
        ['AdvancedLookup', () => typeof AdvancedLookup !== 'undefined' && AdvancedLookup.init()],
        ['IeCalcs', () => typeof IeCalcs !== 'undefined' && IeCalcs.init()],
        ['Dictionary', () => typeof Dictionary !== 'undefined' && Dictionary.init()],
        ['ErrorGuide', () => typeof ErrorGuide !== 'undefined' && ErrorGuide.init()],
        ['Templates', () => typeof Templates !== 'undefined' && Templates.init()],
        ['ParetoAbc', () => typeof ParetoAbc !== 'undefined' && ParetoAbc.init()],
        ['SpcCharts', () => typeof SpcCharts !== 'undefined' && SpcCharts.init()],
        ['AiTranslator', () => typeof AiTranslator !== 'undefined' && AiTranslator.init()],
        ['CapabilityAnalyst', () => typeof CapabilityAnalyst !== 'undefined' && CapabilityAnalyst.init()],
        ['ErgoRisk', () => typeof ErgoRisk !== 'undefined' && ErgoRisk.init()],
        ['DecisionWizard', () => typeof DecisionWizard !== 'undefined' && DecisionWizard.init()],
        ['VsmAnalyst', () => typeof VsmAnalyst !== 'undefined' && VsmAnalyst.init()],
        ['KaizenA3', () => typeof KaizenA3 !== 'undefined' && KaizenA3.init()],
        ['CarbonFootprint', () => typeof CarbonFootprint !== 'undefined' && CarbonFootprint.init()],
        ['AcceptanceSampling', () => typeof AcceptanceSampling !== 'undefined' && AcceptanceSampling.init()],
        ['MonteCarlo', () => typeof MonteCarlo !== 'undefined' && MonteCarlo.init()],
        ['LineBalancing', () => typeof LineBalancing !== 'undefined' && LineBalancing.init()],
        ['License', () => typeof License !== 'undefined' && License.init()]
    ];

    for (const [name, initFn] of moduleInitializers) {
        try {
            initFn();
        } catch (err) {
            console.error(`[App] Modül başlatma hatası (${name}):`, err);
        }
    }

    // Copy events
    const copyLookupBtn = document.getElementById('btn-copy-lookup');
    if (copyLookupBtn) copyLookupBtn.addEventListener('click', () => copyText('lookup-formula-text'));
    
    const copyIfBtn = document.getElementById('btn-copy-if');
    if (copyIfBtn) copyIfBtn.addEventListener('click', () => copyText('if-formula-text'));
    
    const copyAdvLookupBtn = document.getElementById('btn-copy-adv-lookup');
    if (copyAdvLookupBtn) copyAdvLookupBtn.addEventListener('click', () => copyText('adv-lookup-formula-text'));

    // About Modal events
    const aboutBtn = document.getElementById('btn-about-modal');
    const aboutModal = document.getElementById('about-modal');
    const closeAboutBtn = document.getElementById('btn-close-about');
    const okAboutBtn = document.getElementById('btn-ok-about');

    if (aboutBtn && aboutModal) {
        aboutBtn.addEventListener('click', (e) => {
            e.preventDefault();
            aboutModal.classList.remove('hidden');
        });
    }
    const hideAbout = () => {
        if (aboutModal) aboutModal.classList.add('hidden');
    };
    if (closeAboutBtn) closeAboutBtn.addEventListener('click', hideAbout);
    if (okAboutBtn) okAboutBtn.addEventListener('click', hideAbout);

    // Trigger initial language update
    updateUILanguage();
});

// Theme switcher init
function initThemeSwitch() {
    const themeBtn = document.getElementById('theme-toggle');
    if (!themeBtn) return;

    // Set initial button state/icon based on loaded preference
    updateThemeUI(AppState.preferences.theme);

    themeBtn.addEventListener('click', () => {
        const currentTheme = AppState.preferences.theme;
        const newTheme = currentTheme === 'dark' ? 'light' : 'dark';
        AppState.setTheme(newTheme);
        updateThemeUI(newTheme);
    });
}

function updateThemeUI(theme) {
    const themeBtn = document.getElementById('theme-toggle');
    if (!themeBtn) return;
    
    if (theme === 'light') {
        themeBtn.innerHTML = `
            <svg viewBox="0 0 24 24" width="18" height="18">
                <path fill="currentColor" d="M12 7c-2.76 0-5 2.24-5 5s2.24 5 5 5 5-2.24 5-5-2.24-5-5-5zM2 13h2c.55 0 1-.45 1-1s-.45-1-1-1H2c-.55 0-1 .45-1 1s.45 1 1 1zm18 0h2c.55 0 1-.45 1-1s-.45-1-1-1h-2c-.55 0-1 .45-1 1s.45 1 1 1zM11 2v2c0 .55.45 1 1 1s1-.45 1-1V2c0-.55-.45-1-1-1s-1 .45-1 1zm0 18v2c0 .55.45 1 1 1s1-.45 1-1v-2c0-.55-.45-1-1-1s-1 .45-1 1zM5.99 4.58c-.39-.39-1.03-.39-1.41 0s-.39 1.03 0 1.41l1.06 1.06c.39.39 1.03.39 1.41 0s.39-1.03 0-1.41L5.99 4.58zm12.37 12.37c-.39-.39-1.03-.39-1.41 0s-.39 1.03 0 1.41l1.06 1.06c.39.39 1.03.39 1.41 0s.39-1.03 0-1.41l-1.06-1.06zm1.06-12.37c-.39-.39-1.03-.39-1.41 0l-1.06 1.06c-.39.39-.39 1.03 0 1.41s1.03.39 1.41 0l1.06-1.06c.39-.38.39-1.03 0-1.41zm-12.37 12.37c-.39-.39-1.03-.39-1.41 0l-1.06 1.06c-.39.39-.39 1.03 0 1.41s1.03.39 1.41 0l1.06-1.06c.39-.38.39-1.03 0-1.41z"/>
            </svg>
        `;
    } else {
        themeBtn.innerHTML = `
            <svg viewBox="0 0 24 24" width="18" height="18">
                <path fill="currentColor" d="M12.3 2a10 10 0 0 0-1.9-.2 10 10 0 1 0 10.7 10.7 10 10 0 0 0-.2-1.9 8.3 8.3 0 0 1-8.6-8.6z"/>
            </svg>
        `;
    }
}

// Language Switcher (TR/EN Formula Language)
function initLangSwitch() {
    const langCheckbox = document.getElementById('lang-switch');
    if (!langCheckbox) return;

    langCheckbox.addEventListener('change', (e) => {
        const lang = e.target.checked ? 'EN' : 'TR';
        AppState.setLanguage(lang);
        
        // Update separator text in UI
        const sepCharEl = document.getElementById('sep-char');
        if (sepCharEl) {
            sepCharEl.textContent = AppState.currentSeparator === ',' ? ', (Virgül)' : '; (Noktalı Virgül)';
        }

        // Refresh all formula outputs
        if (typeof Simulator !== 'undefined' && Simulator.updateFormula) Simulator.updateFormula();
        if (typeof VLookup !== 'undefined' && VLookup.updateFormula) VLookup.updateFormula();
        if (typeof IfBuilder !== 'undefined' && IfBuilder.updateFormula) IfBuilder.updateFormula();
        if (typeof AdvancedLookup !== 'undefined' && AdvancedLookup.updateFormula) AdvancedLookup.updateFormula();
        if (typeof IeCalcs !== 'undefined' && IeCalcs.updateActiveOutput) IeCalcs.updateActiveOutput();
        if (typeof Dictionary !== 'undefined' && Dictionary.filter) Dictionary.filter();
        if (typeof ParetoAbc !== 'undefined' && ParetoAbc.analyze) ParetoAbc.analyze();
        if (typeof SpcCharts !== 'undefined' && SpcCharts.analyze) SpcCharts.analyze();
        if (typeof CapabilityAnalyst !== 'undefined' && CapabilityAnalyst.updateLanguage) CapabilityAnalyst.updateLanguage();
        if (typeof ErgoRisk !== 'undefined' && ErgoRisk.updateLanguage) ErgoRisk.updateLanguage();
        if (typeof AiTranslator !== 'undefined' && AiTranslator.updateLanguage) AiTranslator.updateLanguage();
        if (typeof DataCleaner !== 'undefined' && DataCleaner.updateLanguage) DataCleaner.updateLanguage();
        if (typeof ChartAdvisor !== 'undefined' && ChartAdvisor.updateLanguage) ChartAdvisor.updateLanguage();
        if (typeof ErrorGuide !== 'undefined' && ErrorGuide.render) ErrorGuide.render();
        if (typeof DecisionWizard !== 'undefined' && DecisionWizard.updateLanguage) DecisionWizard.updateLanguage();
        if (typeof VsmAnalyst !== 'undefined' && VsmAnalyst.updateLanguage) VsmAnalyst.updateLanguage();
        if (typeof KaizenA3 !== 'undefined' && KaizenA3.updateLanguage) KaizenA3.updateLanguage();
        if (typeof CarbonFootprint !== 'undefined' && CarbonFootprint.updateLanguage) CarbonFootprint.updateLanguage();
        if (typeof AcceptanceSampling !== 'undefined' && AcceptanceSampling.updateLanguage) AcceptanceSampling.updateLanguage();
        if (typeof LineBalancing !== 'undefined' && LineBalancing.updateLanguage) LineBalancing.updateLanguage();

        updateUILanguage();
    });
}

// UI texts language translator
function updateUILanguage() {
    const lang = AppState.currentLang;
    
    // Select all elements with data-i18n attribute and translate them
    document.querySelectorAll('[data-i18n]').forEach(el => {
        const key = el.getAttribute('data-i18n');
        el.textContent = I18n.getText(key, lang);
    });

    // Translate inputs with data-i18n-placeholder
    document.querySelectorAll('[data-i18n-placeholder]').forEach(el => {
        const key = el.getAttribute('data-i18n-placeholder');
        el.setAttribute('placeholder', I18n.getText(key, lang));
    });
}

// Sidebar collapse toggle
function initSidebarCollapse() {
    const collapseBtn = document.getElementById('sidebar-collapse-btn');
    const appContainer = document.querySelector('.app-container');
    if (!collapseBtn || !appContainer) return;

    // Apply initial collapsed state from preference
    if (AppState.preferences.sidebarCollapsed) {
        appContainer.classList.add('sidebar-collapsed');
    }

    collapseBtn.addEventListener('click', () => {
        const isCollapsed = appContainer.classList.toggle('sidebar-collapsed');
        AppState.preferences.sidebarCollapsed = isCollapsed;
        AppState.savePreferences();
    });
}
