// IE-Excel Pro v3.0 — Lisans Yönetim Motoru
// Lemon Squeezy API entegrasyonu ile lisans doğrulama ve şifreleme

const crypto = require('crypto');
const os = require('os');
const https = require('https');

class LicenseManager {
    constructor(store, options = {}) {
        this.store = store;
        this.allowTestKeys = Boolean(
            options.allowTestKeys ||
            process.env.IE_ALLOW_TEST_LICENSE === '1' ||
            process.env.NODE_ENV === 'test'
        );
        this.ENCRYPTION_ALGORITHM = 'aes-256-cbc';
        this.OFFLINE_GRACE_DAYS = 14;
        this.CHECK_INTERVAL_DAYS = 7;
        // Lemon Squeezy API endpoint
        this.API_HOST = 'api.lemonsqueezy.com';
        this.API_BASE = '/v1/licenses';
    }

    /**
     * Admin veya geliştirici test anahtarı mı?
     * Yalnızca açıkça test/geliştirme modu etkinleştirildiğinde kabul edilir.
     */
    _isAdminKey(key) {
        if (!this.allowTestKeys) return false;
        if (!key || typeof key !== 'string') return false;
        const upper = key.toUpperCase().trim();
        return upper.startsWith('IETEST-') || upper.startsWith('IEADMIN-');
    }

    /**
     * Makine kimliği oluştur (hostname + username + platform SHA-256 hash)
     */
    _getMachineId() {
        const raw = `${os.hostname()}-${os.userInfo().username}-${os.platform()}`;
        return crypto.createHash('sha256').update(raw).digest('hex').substring(0, 32);
    }

    /**
     * AES-256 ile veri şifrele
     */
    _encrypt(data) {
        try {
            const key = crypto.createHash('sha256').update(this._getMachineId()).digest();
            const iv = crypto.randomBytes(16);
            const cipher = crypto.createCipheriv(this.ENCRYPTION_ALGORITHM, key, iv);
            let encrypted = cipher.update(JSON.stringify(data), 'utf8', 'hex');
            encrypted += cipher.final('hex');
            return { iv: iv.toString('hex'), data: encrypted };
        } catch (e) {
            return null;
        }
    }

    /**
     * AES-256 ile veri deşifrele
     */
    _decrypt(encryptedObj) {
        try {
            if (!encryptedObj || !encryptedObj.iv || !encryptedObj.data) return null;
            const key = crypto.createHash('sha256').update(this._getMachineId()).digest();
            const iv = Buffer.from(encryptedObj.iv, 'hex');
            const decipher = crypto.createDecipheriv(this.ENCRYPTION_ALGORITHM, key, iv);
            let decrypted = decipher.update(encryptedObj.data, 'hex', 'utf8');
            decrypted += decipher.final('utf8');
            return JSON.parse(decrypted);
        } catch (e) {
            return null;
        }
    }

    /**
     * Lemon Squeezy API'sine HTTPS isteği gönder
     */
    _apiRequest(endpoint, method, body) {
        return new Promise((resolve, reject) => {
            const postData = body ? JSON.stringify(body) : '';
            const options = {
                hostname: this.API_HOST,
                port: 443,
                path: `${this.API_BASE}/${endpoint}`,
                method: method,
                headers: {
                    'Content-Type': 'application/json',
                    'Accept': 'application/json'
                }
            };

            if (method === 'POST') {
                options.headers['Content-Length'] = Buffer.byteLength(postData);
            }

            const req = https.request(options, (res) => {
                let data = '';
                res.on('data', (chunk) => { data += chunk; });
                res.on('end', () => {
                    try {
                        resolve(JSON.parse(data));
                    } catch (e) {
                        reject(new Error('Geçersiz API yanıtı'));
                    }
                });
            });

            req.on('error', (e) => reject(e));
            req.setTimeout(10000, () => {
                req.destroy();
                reject(new Error('API zaman aşımı'));
            });

            if (method === 'POST' && postData) {
                req.write(postData);
            }
            req.end();
        });
    }

    /**
     * Yerel depodan lisans durumunu oku
     */
    getStatus() {
        try {
            const encrypted = this.store.get('license');
            if (!encrypted) {
                return { isPremium: false, key: null, expiry: null, lastChecked: null };
            }

            const license = this._decrypt(encrypted);
            if (!license) {
                // Şifre çözülemedi (farklı makine veya bozuk veri)
                this.store.delete('license');
                return { isPremium: false, key: null, expiry: null, lastChecked: null };
            }

            // Offline süre kontrolü (Admin/Test anahtarları hariç)
            if (license.lastChecked && !this._isAdminKey(license.key)) {
                const daysSinceCheck = (Date.now() - new Date(license.lastChecked).getTime()) / (1000 * 60 * 60 * 24);
                if (daysSinceCheck > this.OFFLINE_GRACE_DAYS) {
                    // Offline süre aşıldı — doğrulama gerekiyor
                    return {
                        isPremium: false,
                        key: license.key,
                        expiry: license.expiry,
                        lastChecked: license.lastChecked,
                        needsRevalidation: true
                    };
                }
            }

            return {
                isPremium: license.activated === true,
                key: license.key,
                expiry: license.expiry,
                lastChecked: license.lastChecked
            };
        } catch (e) {
            return { isPremium: false, key: null, expiry: null, lastChecked: null };
        }
    }

    /**
     * Lisans anahtarını aktive et
     */
    async activate(licenseKey) {
        try {
            const instanceId = this._getMachineId();

            // Test/Admin lisansı ise API çağrısı yapmadan doğrudan aktive et
            if (this._isAdminKey(licenseKey)) {
                const licenseData = {
                    key: licenseKey.trim(),
                    activated: true,
                    instanceId: instanceId,
                    expiry: null,
                    lastChecked: new Date().toISOString(),
                    activatedAt: new Date().toISOString()
                };

                const encrypted = this._encrypt(licenseData);
                if (encrypted) {
                    this.store.set('license', encrypted);
                }

                return { success: true, message: 'Admin / Geliştirici lisansı başarıyla aktive edildi!' };
            }
            
            const response = await this._apiRequest('activate', 'POST', {
                license_key: licenseKey,
                instance_name: `${os.hostname()} (${os.platform()})`
            });

            if (response.activated || (response.license_key && response.license_key.status === 'active')) {
                // Başarılı aktivasyon — yerel depoya şifreli kaydet
                const licenseData = {
                    key: licenseKey,
                    activated: true,
                    instanceId: instanceId,
                    expiry: response.license_key?.expires_at || null,
                    lastChecked: new Date().toISOString(),
                    activatedAt: new Date().toISOString()
                };

                const encrypted = this._encrypt(licenseData);
                if (encrypted) {
                    this.store.set('license', encrypted);
                }

                return { success: true, message: 'Lisans başarıyla aktive edildi!' };
            } else {
                const errorMsg = response.error || response.message || 'Geçersiz lisans anahtarı.';
                return { success: false, message: errorMsg };
            }
        } catch (error) {
            return { success: false, message: 'Sunucuya bağlanılamadı: ' + error.message };
        }
    }

    /**
     * Lisansı deaktive et
     */
    async deactivate() {
        try {
            const status = this.getStatus();
            if (status.key) {
                try {
                    await this._apiRequest('deactivate', 'POST', {
                        license_key: status.key,
                        instance_id: this._getMachineId()
                    });
                } catch (e) {
                    // API hatası olsa bile yerel kaydı sil
                }
            }
            this.store.delete('license');
            return { success: true, message: 'Lisans başarıyla kaldırıldı.' };
        } catch (e) {
            this.store.delete('license');
            return { success: true, message: 'Lisans yerel olarak kaldırıldı.' };
        }
    }

    /**
     * Periyodik lisans kontrolü (7 günde bir)
     */
    async periodicCheck() {
        try {
            const status = this.getStatus();
            if (!status.isPremium || !status.key) return status;

            // Admin/Geliştirici lisansları hiçbir zaman iptal edilmez
            if (this._isAdminKey(status.key)) {
                return { isPremium: true, key: status.key };
            }

            // Son kontrolden bu yana yeterince süre geçmiş mi?
            if (status.lastChecked) {
                const daysSinceCheck = (Date.now() - new Date(status.lastChecked).getTime()) / (1000 * 60 * 60 * 24);
                if (daysSinceCheck < this.CHECK_INTERVAL_DAYS) {
                    return status; // Henüz kontrol gerekmez
                }
            }

            // Lemon Squeezy'ye doğrulama isteği
            try {
                const response = await this._apiRequest('validate', 'POST', {
                    license_key: status.key
                });

                if (response.valid || (response.license_key && response.license_key.status === 'active')) {
                    // Lisans hâlâ geçerli — son kontrol tarihini güncelle
                    const encrypted = this.store.get('license');
                    const license = this._decrypt(encrypted);
                    if (license) {
                        license.lastChecked = new Date().toISOString();
                        const reEncrypted = this._encrypt(license);
                        if (reEncrypted) {
                            this.store.set('license', reEncrypted);
                        }
                    }
                    return { isPremium: true, key: status.key };
                } else {
                    // Lisans iptal edilmiş veya süresi dolmuş
                    this.store.delete('license');
                    return { isPremium: false, key: null, revoked: true };
                }
            } catch (networkError) {
                // Ağ hatası — offline tolerans uygula
                return status;
            }
        } catch (e) {
            return { isPremium: false, key: null };
        }
    }
}

module.exports = LicenseManager;
