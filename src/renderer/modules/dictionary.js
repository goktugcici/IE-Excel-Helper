// IE-Excel Pro v2.0 — Formül Sözlüğü Modülü
const Dictionary = {
    init() {
        const filterButtons = document.querySelectorAll('.filter-btn');
        const searchInput = document.getElementById('dict-search');

        if (filterButtons) {
            filterButtons.forEach(btn => {
                btn.addEventListener('click', () => {
                    filterButtons.forEach(b => b.classList.remove('active'));
                    btn.classList.add('active');
                    this.filter();
                });
            });
        }

        if (searchInput) {
            searchInput.addEventListener('input', () => {
                this.filter();
            });
        }

        this.render();
    },

    render(filteredData = dictionaryData) {
        const container = document.getElementById('dict-container');
        if (!container) return;
        container.innerHTML = '';

        if (filteredData.length === 0) {
            container.innerHTML = `<div class="card glass-card" style="grid-column: 1/-1; text-align: center; color: var(--text-secondary);">Aranan kritere uygun formül bulunamadı.</div>`;
            return;
        }

        filteredData.forEach(item => {
            const card = document.createElement('div');
            card.className = 'dict-card';
            
            let categoryName = "Genel";
            if (item.category === 'search') categoryName = "Arama & Eşleştirme";
            if (item.category === 'math') categoryName = "Matematik & İstatistik";
            if (item.category === 'logical') categoryName = "Mantıksal & Koşullu";
            if (item.category === 'text') categoryName = "Metin Fonksiyonları";
            if (item.category === 'planning') categoryName = "Mühendislik & Planlama";
            if (item.category === 'datetime') categoryName = "Zaman & Tarih";

            const titleFormula = AppState.currentLang === 'TR' ? item.tr : item.en;
            const subFormula = AppState.currentLang === 'TR' ? `İngilizce: ${item.en}` : `Türkçe: ${item.tr}`;
            const syntax = AppState.currentLang === 'TR' ? item.syntaxTr : item.syntaxEn;
            const example = AppState.currentLang === 'TR' ? item.exampleTr : item.exampleEn;

            card.innerHTML = `
                <div>
                    <div class="dict-card-header">
                        <div>
                            <div class="dict-formula-tr">${titleFormula}</div>
                            <div class="dict-formula-en">${subFormula}</div>
                        </div>
                        <span class="dict-cat-tag">${categoryName}</span>
                    </div>
                    <p class="dict-desc" style="margin-top: 1rem;">${item.desc}</p>
                </div>
                <div>
                    <div class="form-group" style="margin-bottom: 0.5rem;">
                        <label style="font-size: 0.75rem;">Yazım Kuralı (Syntax):</label>
                        <code class="formula-code block" style="font-size: 0.8rem; background-color: rgba(0,0,0,0.25);">${syntax}</code>
                    </div>
                    <div class="dict-example">
                        <div class="dict-example-title">Örnek Kullanım:</div>
                        <div class="dict-example-val">${example}</div>
                    </div>
                </div>
            `;
            container.appendChild(card);
        });
    },

    filter() {
        const activeFilterBtn = document.querySelector('.filter-btn.active');
        const cat = activeFilterBtn ? activeFilterBtn.getAttribute('data-cat') : 'all';
        const searchInput = document.getElementById('dict-search');
        const query = searchInput ? searchInput.value.toLowerCase().trim() : '';

        const filtered = dictionaryData.filter(item => {
            const matchesCategory = (cat === 'all') || (item.category === cat);
            const matchesQuery = !query || 
                item.tr.toLowerCase().includes(query) || 
                item.en.toLowerCase().includes(query) || 
                item.desc.toLowerCase().includes(query);

            return matchesCategory && matchesQuery;
        });

        this.render(filtered);
    }
};
