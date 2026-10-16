const generators = {
    'uretim_oee': require('./uretim-oee'),
    'calisan_verim': require('./calisan-verim'),
    'kalite_spc': require('./kalite-spc'),
    'sirket_kpi': require('./sirket-kpi'),
    'kapasite_planlama': require('./kapasite-planlama'),
    'hat_dengeleme': require('./hat-dengeleme'),
    'maliyet_analizi': require('./maliyet-analizi'),
    'bakim_yonetimi': require('./bakim-yonetimi'),
    'isg_takip': require('./isg-takip'),
    'enerji_karbon': require('./enerji-karbon'),
    'tedarikci_degerlendirme': require('./tedarikci-degerlendirme'),
    'depo_abc': require('./depo-abc'),
    'yalin_5s': require('./yalin-5s'),
    'kaizen_takip': require('./kaizen-takip'),
    'alti_sigma': require('./alti-sigma'),
    'proje_gantt': require('./proje-gantt'),
    'smed_ayar': require('./smed-ayar'),
    'vsm_deger': require('./vsm-deger'),
    'yalin_fmea': require('./yalin-fmea'),
    'oee_pareto': require('./oee-pareto'),
    'kanban_boyut': require('./kanban-boyut'),
    'tedarik_scor': require('./tedarik-scor'),
    'smart_kpi': require('./smart-kpi'),
    'mrp_hesaplayici': require('./mrp-hesaplayici'),
    'skills_matrix': require('./skills-matrix'),
    'heijunka_box': require('./heijunka-box'),
    'tpm_autonomous': require('./tpm-autonomous'),
    'cost_of_quality': require('./cost-of-quality'),
    'layout_spagetti': require('./layout-spagetti'),
    'zaman_etudu': require('./zaman-etudu'),
    'rop_stok_kontrol': require('./rop-stok-kontrol'),
    'johnson_sequencing': require('./johnson-sequencing'),
    'quality_p_chart': require('./quality-p-chart'),
    'oee_losses_breakdown': require('./oee-losses-breakdown'),
    'energy_sustainability': require('./energy-sustainability'),
    'capability_analyst': require('./capability-analyst'),
    'ergo_risk': require('./ergo-risk')
};

module.exports = {
    generateTemplate: async (templateKey, filePath) => {
        const generator = generators[templateKey];
        if (!generator) {
            throw new Error(`Template key '${templateKey}' not found.`);
        }
        await generator(filePath);
    }
};
