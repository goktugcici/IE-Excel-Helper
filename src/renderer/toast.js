// IE-Excel Pro v2.0 — Toast / Bildirim Sistemi
// Başarı, hata, uyarı ve ilerleme bildirimleri

const Toast = {
    _container: null,
    _queue: [],
    _activeCount: 0,
    _maxVisible: 3,

    /**
     * Bildirim container'ını başlat
     */
    init() {
        if (this._container) return;
        
        this._container = document.createElement('div');
        this._container.className = 'toast-container';
        this._container.id = 'toast-container';
        this._container.setAttribute('role', 'status');
        this._container.setAttribute('aria-live', 'polite');
        document.body.appendChild(this._container);
    },

    /**
     * Bildirim göster
     * @param {string} message - Bildirim metni
     * @param {object} options - Opsiyonlar
     * @param {string} options.type - 'success' | 'error' | 'warning' | 'info' (varsayılan: 'success')
     * @param {number} options.duration - Görünme süresi ms (varsayılan: 3000)
     * @param {string} options.action - Aksiyon buton metni (opsiyonel)
     * @param {function} options.onAction - Aksiyon buton callback (opsiyonel)
     * @param {boolean} options.progress - İlerleme çubuğu göster (varsayılan: false)
     */
    show(message, options = {}) {
        this.init();

        const {
            type = 'success',
            duration = 3000,
            action = null,
            onAction = null,
            progress = false
        } = options;

        const toast = document.createElement('div');
        toast.className = `toast-item toast-${type}`;

        // İkon seç
        const icons = {
            success: '<svg viewBox="0 0 24 24" width="20" height="20"><path fill="currentColor" d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm-2 15l-5-5 1.41-1.41L10 14.17l7.59-7.59L19 8l-9 9z"/></svg>',
            error: '<svg viewBox="0 0 24 24" width="20" height="20"><path fill="currentColor" d="M12 2C6.47 2 2 6.47 2 12s4.47 10 10 10 10-4.47 10-10S17.53 2 12 2zm5 13.59L15.59 17 12 13.41 8.41 17 7 15.59 10.59 12 7 8.41 8.41 7 12 10.59 15.59 7 17 8.41 13.41 12 17 15.59z"/></svg>',
            warning: '<svg viewBox="0 0 24 24" width="20" height="20"><path fill="currentColor" d="M1 21h22L12 2 1 21zm12-3h-2v-2h2v2zm0-4h-2v-4h2v4z"/></svg>',
            info: '<svg viewBox="0 0 24 24" width="20" height="20"><path fill="currentColor" d="M12 2C6.48 2 2 6.48 2 12s4.48 10 10 10 10-4.48 10-10S17.52 2 12 2zm1 15h-2v-6h2v6zm0-8h-2V7h2v2z"/></svg>'
        };

        let html = `
            <div class="toast-icon">${icons[type]}</div>
            <div class="toast-content">
                <span class="toast-message"></span>
                ${action ? `<button class="toast-action-btn">${action}</button>` : ''}
            </div>
            <button class="toast-close-btn" aria-label="Kapat">✕</button>
        `;

        if (progress) {
            html += `<div class="toast-progress"><div class="toast-progress-bar"></div></div>`;
        }

        toast.innerHTML = html;
        const msgSpan = toast.querySelector('.toast-message');
        if (msgSpan) {
            msgSpan.textContent = message;
            msgSpan.style.whiteSpace = 'pre-line';
        }

        // Kapatma butonu
        toast.querySelector('.toast-close-btn').addEventListener('click', () => {
            this._dismiss(toast);
        });

        // Aksiyon butonu
        if (action && onAction) {
            toast.querySelector('.toast-action-btn').addEventListener('click', () => {
                onAction();
                this._dismiss(toast);
            });
        }

        // Container'a ekle
        this._container.appendChild(toast);
        this._activeCount++;

        // Animasyonlu giriş
        requestAnimationFrame(() => {
            toast.classList.add('toast-visible');
        });

        // İlerleme çubuğu animasyonu
        if (progress) {
            const progressBar = toast.querySelector('.toast-progress-bar');
            progressBar.style.transition = `width ${duration}ms linear`;
            requestAnimationFrame(() => {
                progressBar.style.width = '0%';
            });
        }

        // Otomatik kaldırma
        if (duration > 0) {
            setTimeout(() => {
                this._dismiss(toast);
            }, duration);
        }

        return toast;
    },

    /**
     * Bildirimi kaldır
     */
    _dismiss(toast) {
        if (!toast || !toast.parentNode) return;
        
        toast.classList.remove('toast-visible');
        toast.classList.add('toast-exit');

        setTimeout(() => {
            if (toast.parentNode) {
                toast.parentNode.removeChild(toast);
                this._activeCount--;
            }
        }, 300);
    },

    // Kısayol fonksiyonlar
    success(message, options = {}) {
        return this.show(message, { ...options, type: 'success' });
    },

    error(message, options = {}) {
        return this.show(message, { ...options, type: 'error', duration: 5000 });
    },

    warning(message, options = {}) {
        return this.show(message, { ...options, type: 'warning', duration: 4000 });
    },

    info(message, options = {}) {
        return this.show(message, { ...options, type: 'info' });
    },

    /**
     * İlerleme bildirimi (Excel yazılırken kullanılır)
     */
    progress(message) {
        return this.show(message, { type: 'info', progress: true, duration: 0 });
    }
};
