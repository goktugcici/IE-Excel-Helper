// IE-Excel Pro v2.0 — Hata Çözüm Kılavuzu Modülü
const ErrorGuide = {
    init() {
        this.render();
        // Redraw on language changes
        if (typeof AppState !== 'undefined') {
            AppState.on('languageChanged', () => {
                this.render();
            });
        }
    },

    render() {
        const container = document.getElementById('templates-container'); // wait, the errors container in HTML is errors-grid
        const grid = document.querySelector('.errors-grid');
        if (!grid) return;
        grid.innerHTML = '';

        const lang = AppState.currentLang;

        errorCodesData.forEach(item => {
            const card = document.createElement('div');
            card.className = 'card error-card';

            const badge = lang === 'TR' ? item.badgeTr : item.badgeEn;
            const title = lang === 'TR' ? item.titleTr : item.titleEn;
            const desc = lang === 'TR' ? item.descTr : item.descEn;
            const solutions = lang === 'TR' ? item.solutionTr : item.solutionEn;

            const solutionHtml = solutions.map(sol => `<li>${sol}</li>`).join('');

            card.innerHTML = `
                <div class="error-header">
                    <span class="error-badge">${badge}</span>
                    <h3>${title}</h3>
                </div>
                <p class="error-desc">${desc}</p>
                <div class="error-solution">
                    <h4>${lang === 'TR' ? 'Nasıl Çözülür?' : 'How to Solve?'}</h4>
                    <ul>
                        ${solutionHtml}
                    </ul>
                </div>
            `;
            grid.appendChild(card);
        });
    }
};
