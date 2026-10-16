// IE-Excel Pro v2.0 — Hazır Şablon Kütüphanesi Modülü (templates.js)
// Handles categories filtering, search, favorite templates toggling, preview modal, and bulk download

const Templates = {
    activeCategory: 'all',
    searchQuery: '',
    activePreviewTemplate: null,

    init() {
        const container = document.getElementById('templates-container');
        if (!container) return;

        // Categories filters
        const filtersContainer = document.getElementById('template-categories-filter');
        if (filtersContainer) {
            filtersContainer.querySelectorAll('.filter-btn').forEach(btn => {
                btn.addEventListener('click', () => {
                    filtersContainer.querySelectorAll('.filter-btn').forEach(b => {
                        b.classList.remove('btn-primary', 'active');
                        b.classList.add('btn-secondary');
                    });
                    btn.classList.add('btn-primary', 'active');
                    btn.classList.remove('btn-secondary');

                    this.activeCategory = btn.getAttribute('data-category');
                    this.render();
                });
            });
        }

        // Search input
        const searchInput = document.getElementById('template-search-input');
        if (searchInput) {
            searchInput.addEventListener('input', (e) => {
                this.searchQuery = e.target.value.toLowerCase().trim();
                this.render();
            });
        }

        // Bulk download button
        const bulkBtn = document.getElementById('btn-templates-bulk-download');
        if (bulkBtn) {
            bulkBtn.addEventListener('click', () => this.bulkDownload());
        }

        // Preview modal close
        const closeBtn = document.getElementById('btn-close-tpl-modal');
        if (closeBtn) {
            closeBtn.addEventListener('click', () => this.closePreview());
        }

        const previewModal = document.getElementById('template-preview-modal');
        if (previewModal) {
            previewModal.addEventListener('click', (e) => {
                if (e.target === previewModal) {
                    this.closePreview();
                }
            });
        }

        // Preview modal actions
        const favBtn = document.getElementById('btn-tpl-preview-favorite');
        if (favBtn) {
            favBtn.addEventListener('click', () => {
                if (this.activePreviewTemplate) {
                    AppState.toggleFavoriteTemplate(this.activePreviewTemplate.key);
                    this.updatePreviewFavoriteButton();
                    this.render(); // Refresh grid stars
                }
            });
        }

        const downloadBtn = document.getElementById('btn-tpl-preview-download');
        if (downloadBtn) {
            downloadBtn.addEventListener('click', () => {
                if (this.activePreviewTemplate) {
                    this.download(this.activePreviewTemplate.key, this.activePreviewTemplate.file);
                    this.closePreview();
                }
            });
        }

        // Listen for favorite changes to keep UI in sync
        AppState.on('favoritesChanged', () => {
            this.render();
        });

        // Initial render
        this.render();
    },

    getTemplateCategory(key) {
        const uretimKeys = [
            'uretim_oee', 'calisan_verim', 'kapasite_planlama', 'hat_dengeleme',
            'smed_ayar', 'heijunka_box', 'tpm_autonomous', 'oee_losses_breakdown',
            'bakim_yonetimi', 'zaman_etudu', 'johnson_sequencing'
        ];
        const stokKeys = [
            'sirket_kpi', 'tedarikci_degerlendirme', 'depo_abc', 'kanban_boyut',
            'tedarik_scor', 'mrp_hesaplayici', 'rop_stok_kontrol'
        ];
        const kaliteKeys = [
            'kalite_spc', 'enerji_karbon', 'yalin_5s', 'kaizen_takip',
            'alti_sigma', 'vsm_deger', 'yalin_fmea', 'cost_of_quality',
            'layout_spagetti', 'quality_p_chart', 'energy_sustainability',
            'oee_pareto', 'capability_analyst', 'ergo_risk', 'acceptance_sampling'
        ];
        const projeKeys = [
            'proje_gantt', 'smart_kpi', 'skills_matrix', 'maliyet_analizi',
            'isg_takip', 'decision_wizard', 'kaizen_a3', 'carbon_footprint'
        ];

        if (uretimKeys.includes(key)) return 'uretim';
        if (stokKeys.includes(key)) return 'stok';
        if (kaliteKeys.includes(key)) return 'kalite';
        if (projeKeys.includes(key)) return 'proje';
        return 'other';
    },

    getFilteredTemplates() {
        const favorites = AppState.preferences.favoriteTemplates || [];

        return templatesList.filter(tpl => {
            // Category filter
            if (this.activeCategory === 'favorites') {
                if (!favorites.includes(tpl.key)) return false;
            } else if (this.activeCategory !== 'all') {
                const cat = this.getTemplateCategory(tpl.key);
                if (cat !== this.activeCategory) return false;
            }

            // Search filter
            if (this.searchQuery) {
                const matchName = tpl.name.toLowerCase().includes(this.searchQuery);
                const matchDesc = tpl.desc.toLowerCase().includes(this.searchQuery);
                const matchKpis = tpl.kpis.toLowerCase().includes(this.searchQuery);
                return matchName || matchDesc || matchKpis;
            }

            return true;
        });
    },

    render() {
        const container = document.getElementById('templates-container');
        if (!container) return;

        const filtered = this.getFilteredTemplates();
        const favorites = AppState.preferences.favoriteTemplates || [];
        const lang = AppState.currentLang;

        if (filtered.length === 0) {
            container.innerHTML = `
                <div class="search-empty" style="grid-column: 1 / -1; padding: 4rem 1rem;">
                    ${lang === 'TR' ? 'Eşleşen şablon bulunamadı.' : 'No matching templates found.'}
                </div>
            `;
            return;
        }

        container.innerHTML = '';
        filtered.forEach(tpl => {
            const isFav = favorites.includes(tpl.key);
            const card = document.createElement('div');
            card.className = 'template-card card glass-card';
            card.style.display = 'flex';
            card.style.flexDirection = 'column';
            card.style.justifyContent = 'space-between';
            card.style.cursor = 'pointer';

            card.innerHTML = `
                <div class="template-card-main-click">
                    <div class="template-card-header" style="display: flex; align-items: flex-start; justify-content: space-between; gap: 0.5rem; margin-bottom: 1rem;">
                        <div style="display: flex; align-items: center; gap: 0.75rem;">
                            <div class="template-icon" style="font-size: 1.5rem; background-color: rgba(255,255,255,0.04); padding: 0.4rem; border-radius: 8px; width: 40px; height: 40px; display: flex; align-items: center; justify-content: center;">${tpl.icon}</div>
                            <div class="template-title" style="font-weight: 700; font-size: 1.05rem; color: #ffffff;">${tpl.name}</div>
                        </div>
                        <span class="favorite-star-indicator" style="font-size: 1.1rem; color: var(--warning-orange);">${isFav ? '⭐' : ''}</span>
                    </div>
                    <p class="template-desc" style="font-size: 0.85rem; color: var(--text-secondary); line-height: 1.5; margin-bottom: 1.25rem;">${tpl.desc}</p>
                    <div class="template-meta" style="border-top: 1px solid rgba(255,255,255,0.05); padding-top: 0.75rem; margin-bottom: 1.25rem;">
                        <div class="template-kpis-title" style="font-size: 0.75rem; font-weight: 700; color: var(--text-secondary); text-transform: uppercase; margin-bottom: 0.25rem;">KPI / Metrikler</div>
                        <div class="template-kpis-val" style="font-size: 0.85rem; font-weight: 600; color: var(--accent-cyan);">${tpl.kpis}</div>
                    </div>
                </div>
                <div class="template-actions" style="display: flex; gap: 0.5rem;">
                    <button class="btn btn-secondary btn-preview-tpl" style="flex: 1; padding: 0.5rem 0.75rem; font-size: 0.85rem;">
                        ${lang === 'TR' ? 'Önizle' : 'Preview'}
                    </button>
                    <button class="btn btn-primary btn-download-tpl" data-key="${tpl.key}" data-file="${tpl.file}" style="flex: 2; padding: 0.5rem 0.75rem; font-size: 0.85rem; display: flex; align-items: center; justify-content: center; gap: 4px;">
                        <svg viewBox="0 0 24 24" width="14" height="14">
                            <path fill="currentColor" d="M19.35 10.04C18.67 6.59 15.64 4 12 4 9.11 4 6.6 5.64 5.35 8.04 2.34 8.36 0 10.91 0 14c0 3.31 2.69 6 6 6h13c2.76 0 5-2.24 5-5 0-2.64-2.05-4.78-4.65-4.96zM17 13l-5 5-5-5h3V9h4v4h3z"/>
                        </svg>
                        <span>${lang === 'TR' ? 'İndir' : 'Download'}</span>
                    </button>
                </div>
            `;

            // Open preview modal on main click
            card.querySelector('.template-card-main-click').addEventListener('click', () => {
                this.openPreview(tpl);
            });

            card.querySelector('.btn-preview-tpl').addEventListener('click', (e) => {
                e.stopPropagation();
                this.openPreview(tpl);
            });

            card.querySelector('.btn-download-tpl').addEventListener('click', (e) => {
                e.stopPropagation();
                this.download(tpl.key, tpl.file);
            });

            container.appendChild(card);
        });
    },

    openPreview(tpl) {
        this.activePreviewTemplate = tpl;
        const modal = document.getElementById('template-preview-modal');
        if (!modal) return;

        const lang = AppState.currentLang;
        const categoriesLabels = {
            uretim: lang === 'TR' ? 'Operasyon & Üretim' : 'Operations & Production',
            stok: lang === 'TR' ? 'Stok & Tedarik Zinciri' : 'Stock & Supply Chain',
            kalite: lang === 'TR' ? 'Kalite & Yalın Yönetim' : 'Quality & Lean Management',
            proje: lang === 'TR' ? 'Yönetim & Proje Planlama' : 'Management & Project Planning',
            other: lang === 'TR' ? 'Diğer' : 'Other'
        };

        document.getElementById('tpl-preview-name').textContent = tpl.name;
        document.getElementById('tpl-preview-icon').textContent = tpl.icon;
        document.getElementById('tpl-preview-desc').textContent = tpl.desc;
        document.getElementById('tpl-preview-kpis').textContent = tpl.kpis;
        
        const cat = this.getTemplateCategory(tpl.key);
        document.getElementById('tpl-preview-category').textContent = categoriesLabels[cat] || cat;

        this.updatePreviewFavoriteButton();

        modal.classList.remove('hidden');
    },

    closePreview() {
        const modal = document.getElementById('template-preview-modal');
        if (modal) modal.classList.add('hidden');
        this.activePreviewTemplate = null;
    },

    updatePreviewFavoriteButton() {
        const favBtn = document.getElementById('btn-tpl-preview-favorite');
        if (!favBtn || !this.activePreviewTemplate) return;

        const favorites = AppState.preferences.favoriteTemplates || [];
        const isFav = favorites.includes(this.activePreviewTemplate.key);
        const lang = AppState.currentLang;

        favBtn.innerHTML = isFav 
            ? `🌟 ${lang === 'TR' ? 'Favorilerden Çıkar' : 'Remove Favorite'}` 
            : `⭐ ${lang === 'TR' ? 'Favorilere Ekle' : 'Add to Favorites'}`;
    },

    async download(templateKey, fileName) {
        const lang = AppState.currentLang;
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', lang));
            return;
        }

        // Freemium limit kontrolü
        if (!AppState.isPremium) {
            let downloaded = [];
            try {
                downloaded = JSON.parse(localStorage.getItem('ie-downloaded-templates') || '[]');
            } catch (e) {
                downloaded = [];
            }
            
            if (!downloaded.includes(templateKey)) {
                if (downloaded.length >= License.FREE_TEMPLATE_LIMIT) {
                    License.showPaywall('templates');
                    return;
                }
            }
        }

        try {
            const filePath = await window.electronAPI.saveFile(fileName);
            if (!filePath) return; // User cancelled

            Toast.info(lang === 'TR' ? "Şablon hazırlanıyor ve formüller optimize ediliyor..." : "Preparing template and optimizing formulas...");
            const result = await window.electronAPI.generateTemplate(templateKey, filePath);
            
            if (result.success) {
                Toast.success(lang === 'TR' ? "Şablon başarıyla oluşturuldu ve kaydedildi!" : "Template successfully created and saved!");
                
                // İndirilenler listesine ekle
                if (!AppState.isPremium) {
                    let downloaded = [];
                    try {
                        downloaded = JSON.parse(localStorage.getItem('ie-downloaded-templates') || '[]');
                    } catch (e) {}
                    if (!downloaded.includes(templateKey)) {
                        downloaded.push(templateKey);
                        localStorage.setItem('ie-downloaded-templates', JSON.stringify(downloaded));
                    }
                }
            } else {
                Toast.error((lang === 'TR' ? "Şablon oluşturulamadı: " : "Failed to create template: ") + result.error);
            }
        } catch (err) {
            console.error("Şablon indirme işlemi başarısız:", err);
            Toast.error((lang === 'TR' ? "Hata oluştu: " : "Error: ") + err.message);
        }
    },

    async bulkDownload() {
        const lang = AppState.currentLang;
        if (!AppState.isDesktop) {
            Toast.error(I18n.getText('toastDesktopOnly', lang));
            return;
        }

        if (!AppState.isPremium) {
            License.showPaywall('templates');
            return;
        }

        const filtered = this.getFilteredTemplates();
        if (filtered.length === 0) {
            Toast.error(lang === 'TR' ? "İndirilecek hiçbir şablon bulunamadı!" : "No templates found to download!");
            return;
        }

        try {
            // Pick destination directory
            const dirPath = await window.electronAPI.selectDirectory();
            if (!dirPath) return; // Canceled

            Toast.info(lang === 'TR' ? "Toplu şablon indirme başlatıldı..." : "Bulk download started...");
            
            let successCount = 0;
            let failCount = 0;

            for (const tpl of filtered) {
                // Construct target file path
                const separator = '\\'; // Windows default
                const fullPath = dirPath + separator + tpl.file;
                
                try {
                    const result = await window.electronAPI.generateTemplate(tpl.key, fullPath);
                    if (result.success) {
                        successCount++;
                    } else {
                        failCount++;
                    }
                } catch (e) {
                    failCount++;
                }
            }

            if (failCount === 0) {
                Toast.success(lang === 'TR' 
                    ? `Başarılı! ${successCount} adet şablon seçilen klasöre kaydedildi.` 
                    : `Success! ${successCount} templates saved to the selected folder.`
                );
            } else {
                Toast.info(lang === 'TR'
                    ? `İşlem tamamlandı. Başarılı: ${successCount}, Başarısız: ${failCount}`
                    : `Process complete. Success: ${successCount}, Failed: ${failCount}`
                );
            }
        } catch (err) {
            Toast.error((lang === 'TR' ? "Toplu indirme hatası: " : "Bulk download error: ") + err.message);
        }
    }
};

window.Templates = Templates;
