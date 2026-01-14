/**
 * PPTX Scan Pro - Core Logic
 * Granular & Rigid Analysis Version
 */

document.addEventListener('DOMContentLoaded', () => {
    // UI Elements
    const tabs = document.querySelectorAll('.tab-btn');
    const tabContents = document.querySelectorAll('.tab-content');
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('pptx-input');
    const loader = document.getElementById('loader');
    const results = document.getElementById('results');
    const analyzeLinkBtn = document.getElementById('analyze-link-btn');
    const slidesUrlInput = document.getElementById('slides-url');
    const strictnessSelect = document.getElementById('strictness');

    // Rules from rules.md and Branding Guidelines
    const RULES = {
        allowedFonts: ['Montserrat', 'Inter', 'Arial'],
        titleIdealSize: 50,
        titleMinSize: 35,
        bodyIdealSize: 18,
        bodyMinSize: 18, // Restored to 18pt as per original rules.md
        maxFonts: 2,
        colors: {
            primary: '#004f92',
            secondary: '#063763',
            background: '#ffffff',
            text: '#333333'
        },
        neonThreshold: 220,
        roi: {
            reviewTimePerSlide_Min: 5, // Minutes manual review per slide
            designErrorCost_USD: 50,   // Cost per brand violation risk
            revenueImpact_Inconsistency: 0.15 // 15% revenue drop avg per Lucidpress
        }
    };

    // State
    let analysisData = {
        fonts: new Set(),
        titleFonts: new Set(),
        fontDetails: [],
        colors: new Set(), // Set of hex strings
        neonColors: new Set(),
        images: [],
        slideCount: 0,
        slides: [], // Array of { number: i, errors: [], data: {} }
        score: { typography: 10, hierarchy: 10, colors: 10, images: 10 },
        suggestions: []
    };

    // Tab Switching
    tabs.forEach(tab => {
        tab.addEventListener('click', () => {
            tabs.forEach(t => t.classList.remove('active'));
            tabContents.forEach(c => c.classList.remove('active'));
            tab.classList.add('active');
            document.getElementById(`${tab.dataset.tab}-tab`).classList.add('active');
        });
    });

    // File Upload Handling
    dropZone.addEventListener('click', () => fileInput.click());
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('drag-over');
    });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('drag-over');
        const file = e.dataTransfer.files[0];
        if (file && file.name.endsWith('.pptx')) {
            processFile(file);
        } else {
            alert('Por favor, envie um arquivo .pptx válido.');
        }
    });

    fileInput.addEventListener('change', (e) => {
        const file = e.target.files[0];
        if (file) processFile(file);
    });

    analyzeLinkBtn.addEventListener('click', () => {
        const url = slidesUrlInput.value.trim();
        if (!url) return alert('Por favor, insira um link.');

        let processedUrl = url;
        if (url.includes('docs.google.com/presentation/d/')) {
            const idMatch = url.match(/\/d\/([^\/]+)/);
            if (idMatch) {
                processedUrl = `https://docs.google.com/presentation/d/${idMatch[1]}/export/pptx`;

                // Show high-impact direct download link
                const exportContainer = document.getElementById('export-link-container');
                const exportLink = document.getElementById('direct-export-link');

                exportLink.href = processedUrl;
                exportContainer.classList.remove('hidden');

                // Alert the user
                alert("Para analisar, clique no novo botão 'Baixar Arquivo' que apareceu e depois faça o upload do arquivo baixado.");
            } else {
                alert("URL do Google Slides não reconhecida.");
            }
        } else {
            alert("Por favor, use um link válido do Google Slides.");
        }
    });

    // fetchFileFromUrl is deprecated due to CORS limitations, keeping for potential local sources
    async function fetchFileFromUrl(url) {
        showLoader(true);
        try {
            const response = await fetch(url);
            if (!response.ok) throw new Error('Falha ao acessar o recurso.');
            const blob = await response.blob();
            const file = new File([blob], "presentation.pptx", { type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" });
            processFile(file);
        } catch (err) {
            console.warn(`CORS block on direct fetch: ${err.message}`);
            showLoader(false);
        }
    }

    function showLoader(show) {
        if (show) {
            loader.classList.remove('hidden');
            results.classList.add('hidden');
            document.querySelector('.hero-section').classList.add('hidden');
        } else {
            loader.classList.add('hidden');
        }
    }

    async function processFile(file) {
        showLoader(true);
        const strictness = parseInt(strictnessSelect.value);

        analysisData = {
            fonts: new Set(),
            titleFonts: new Set(),
            fontDetails: [],
            colors: new Set(),
            neonColors: new Set(),
            images: [],
            slideCount: 0,
            slides: [],
            score: { typography: 10, hierarchy: 10, colors: 10, images: 10 },
            suggestions: []
        };

        try {
            // Safety check for large files
            if (file.size > 100 * 1024 * 1024) { // 100MB limit
                throw new Error("Arquivo muito grande. O limite para análise segura é 100MB.");
            }

            const zip = await JSZip.loadAsync(file);
            const parser = new DOMParser();

            const presXml = await zip.file("ppt/presentation.xml").async("string");
            const presDoc = parser.parseFromString(presXml, "text/xml");
            const slidesElements = presDoc.getElementsByTagName("p:sldId");
            analysisData.slideCount = slidesElements.length;

            const themeXml = await zip.file("ppt/theme/theme1.xml").async("string");
            if (themeXml) {
                const themeDoc = parser.parseFromString(themeXml, "text/xml");
                extractThemeData(themeDoc);
            }

            // CHUNKED PROCESSING: Process slides in batches of 5 to avoid browser freeze
            for (let i = 1; i <= analysisData.slideCount; i++) {
                const slideFile = zip.file(`ppt/slides/slide${i}.xml`);
                if (slideFile) {
                    const slideXml = await slideFile.async("string");
                    const slideDoc = parser.parseFromString(slideXml, "text/xml");
                    const slideData = extractSlideData(slideDoc, i);
                    analysisData.slides.push(slideData);
                }

                // Every 5 slides, release the thread
                if (i % 5 === 0) {
                    await new Promise(resolve => setTimeout(resolve, 0));
                }
            }

            // Memory-efficient media extraction
            const mediaFiles = zip.file(/^ppt\/media\/.+/);
            for (let j = 0; j < mediaFiles.length; j++) {
                const mediaFile = mediaFiles[j];
                // Get size without loading the whole blob if possible, or use uint8array
                // JSZip v3 internals store uncompressed size in _data for speed
                const size = mediaFile._data ? mediaFile._data.uncompressedSize : 0;

                analysisData.images.push({
                    name: mediaFile.name,
                    size: size
                });

                if (j % 10 === 0) await new Promise(resolve => setTimeout(resolve, 0));
            }

            calculateScore(strictness);

            // Final defensive delay before heavy DOM render
            setTimeout(() => {
                renderResults();
            }, 100);

        } catch (err) {
            console.error(err);
            alert("Erro ao processar: " + err.message);
        } finally {
            showLoader(false);
        }
    }

    function extractThemeData(doc) {
        const clrScheme = doc.getElementsByTagName("a:clrScheme")[0];
        if (clrScheme) {
            const srgbClrs = clrScheme.getElementsByTagName("a:srgbClr");
            for (let clr of srgbClrs) {
                const hex = clr.getAttribute('val');
                checkColor(hex);
            }
        }
    }

    function checkColor(hex) {
        if (!hex) return;
        const color = `#${hex.toLowerCase()}`;
        analysisData.colors.add(color);

        // Neon detection (rough heuristic: very high RGB values)
        const r = parseInt(hex.substring(0, 2), 16);
        const g = parseInt(hex.substring(2, 4), 16);
        const b = parseInt(hex.substring(4, 6), 16);

        // Neon colors often have at least two channels very high
        const highCount = [r, g, b].filter(v => v > RULES.neonThreshold).length;
        if (highCount >= 2) {
            analysisData.neonColors.add(color);
        }
    }

    function extractSlideData(doc, slideNum) {
        const slideInfo = {
            number: slideNum,
            errors: [],
            fonts: new Set(),
            titleFonts: new Set(),
            sizes: []
        };

        const shapes = doc.getElementsByTagName("p:sp");
        for (let shape of shapes) {
            let isTitle = false;
            const ph = shape.getElementsByTagName("p:ph")[0];
            if (ph && (ph.getAttribute('type') === 'title' || ph.getAttribute('type') === 'ctrTitle')) {
                isTitle = true;
            }

            const rPrs = shape.getElementsByTagName("a:rPr");
            for (let rPr of rPrs) {
                // Font
                const latin = rPr.getElementsByTagName("a:latin")[0];
                if (latin) {
                    const fontName = latin.getAttribute('typeface');
                    if (fontName) {
                        analysisData.fonts.add(fontName);
                        slideInfo.fonts.add(fontName);
                        if (isTitle) {
                            analysisData.titleFonts.add(fontName);
                            slideInfo.titleFonts.add(fontName);
                        }
                    }
                }

                // Size
                const size = rPr.getAttribute('sz');
                if (size) {
                    const pt = parseInt(size) / 100;
                    slideInfo.sizes.push({ size: pt, isTitle: isTitle });
                    analysisData.fontDetails.push({ size: pt, isTitle: isTitle });

                    if (isTitle && pt < RULES.titleMinSize) {
                        slideInfo.errors.push({
                            msg: `Título com fonte muito pequena (${pt}pt).`,
                            fix: `Aumente para pelo menos ${RULES.titleMinSize}pt para garantir legibilidade corporativa.`
                        });
                    } else if (isTitle && pt < RULES.titleIdealSize) {
                        slideInfo.errors.push({
                            msg: `Título abaixo do padrão premium (${pt}pt).`,
                            fix: `Use ${RULES.titleIdealSize}pt+ para impacto visual máximo.`
                        });
                    }

                    if (!isTitle && pt < RULES.bodyMinSize) {
                        slideInfo.errors.push({
                            msg: `Texto do corpo abaixo do limite de acessibilidade (${pt}pt).`,
                            fix: `Aumente para no mínimo ${RULES.bodyMinSize}pt.`
                        });
                    }
                }

                // Color
                const srgb = rPr.getElementsByTagName("a:srgbClr")[0];
                if (srgb) {
                    const hex = srgb.getAttribute('val');
                    checkColor(hex);
                }
            }
        }

        // Check fonts allowed on this slide
        slideInfo.fonts.forEach(f => {
            if (!RULES.allowedFonts.includes(f)) {
                slideInfo.errors.push({
                    msg: `Fonte 'não-compliance' detectada: ${f}.`,
                    fix: `Substitua por ${RULES.allowedFonts[0]} ou ${RULES.allowedFonts[1]}.`
                });
            }
        });

        return slideInfo;
    }

    function calculateScore(strictness) {
        const multiplier = strictness; // 1, 2, or 3

        // 1. Typography
        const fontsArr = Array.from(analysisData.fonts);
        if (fontsArr.length > RULES.maxFonts) {
            analysisData.score.typography -= (fontsArr.length - RULES.maxFonts) * (1 * multiplier);
            analysisData.suggestions.push(`Reduza o número de fontes (${fontsArr.length} detectadas). Máximo permitido: ${RULES.maxFonts}.`);
        }

        const invalidFonts = fontsArr.filter(f => !RULES.allowedFonts.includes(f));
        if (invalidFonts.length > 0) {
            analysisData.score.typography -= invalidFonts.length * (1.5 * multiplier);
            analysisData.suggestions.push(`Substitua as fontes ${invalidFonts.join(', ')} por Montserrat, Inter ou Arial.`);
        }

        // 2. Hierarchy
        const allErrors = analysisData.slides.flatMap(s => s.errors);
        const hierarchyErrors = allErrors.filter(e => e.includes('tamanh') || e.includes('pequen'));
        if (hierarchyErrors.length > 0) {
            analysisData.score.hierarchy -= Math.min(5, (hierarchyErrors.length * 0.5 * multiplier));
            analysisData.suggestions.push("Ajuste a hierarquia de tamanhos de fonte conforme as Regras de Ouro.");
        }

        // 3. Colors
        if (analysisData.neonColors.size > 0) {
            analysisData.score.colors -= (analysisData.neonColors.size * multiplier);
            analysisData.suggestions.push("Remova cores 'neon' que prejudicam o profissionalismo.");
        }

        // 4. Images
        const lowQuality = analysisData.images.filter(img => img.size < 100000); // 100kb rule
        if (lowQuality.length > 0) {
            analysisData.score.images -= Math.min(5, (lowQuality.length * 0.5 * multiplier));
            analysisData.suggestions.push(`${lowQuality.length} imagens estão abaixo de 100kb (possível baixa qualidade).`);
        }

        const watermarkKeywords = ['shutterstock', 'adobestock', 'dreamstime', 'istock', 'watermark', 'marca d', 'stock'];
        const suspiciousImages = analysisData.images.filter(img =>
            watermarkKeywords.some(kw => img.name.toLowerCase().includes(kw))
        );
        if (suspiciousImages.length > 0) {
            analysisData.score.images -= (5 * multiplier);
            analysisData.suggestions.push("DETECÇÃO CRÍTICA: Remova imagens com marcas d'água de bancos de imagem.");
        }

        for (let key in analysisData.score) {
            analysisData.score[key] = Math.max(0, Math.min(10, analysisData.score[key]));
        }
    }

    function renderResults() {
        results.classList.remove('hidden');
        document.getElementById('roi-dashboard').classList.remove('hidden');
        document.getElementById('top-roi-stats').classList.remove('hidden');

        const total = (analysisData.score.typography + analysisData.score.hierarchy + analysisData.score.colors + analysisData.score.images) / 4;
        const compliancePct = (total * 10).toFixed(0);

        document.getElementById('final-score-badge').innerText = total.toFixed(1);
        document.getElementById('header-compliance').innerText = `${compliancePct}%`;

        // ROI Calculation
        const timeSaved = (analysisData.slideCount * RULES.roi.reviewTimePerSlide_Min) / 60;
        const riskMitigated = analysisData.slides.reduce((acc, s) => acc + s.errors.length, 0);
        const revenueImpact = total > 9 ? 33 : (total > 7 ? 15 : 0);

        document.getElementById('roi-time-saved').innerText = `${timeSaved.toFixed(1)}h`;
        document.getElementById('roi-risk-detection').innerText = riskMitigated;
        document.getElementById('roi-revenue-impact').innerText = `+${revenueImpact}%`;
        document.getElementById('header-roi').innerText = `$${(riskMitigated * RULES.roi.designErrorCost_USD).toLocaleString()}`;

        const commentary = document.getElementById('score-commentary');
        if (total >= 9.5) commentary.innerText = "Excelente! Conformidade Enterprise validada.";
        else if (total >= 8) commentary.innerText = "Aprovado com ressalvas. Pequenos riscos detectados.";
        else commentary.innerText = "ALERTA DE MARCA: Risco crítico de inconsistência detectado.";

        const fontList = document.getElementById('font-list');
        fontList.innerHTML = '';
        renderFontCategory(fontList, "Títulos", Array.from(analysisData.titleFonts));
        renderFontCategory(fontList, "Corpo/Outros", Array.from(analysisData.fonts).filter(f => !analysisData.titleFonts.has(f)));

        const colorList = document.getElementById('color-list');
        colorList.innerHTML = '';
        analysisData.colors.forEach(c => {
            const isNeon = analysisData.neonColors.has(c);
            const isBrand = c === RULES.colors.primary || c === RULES.colors.secondary;
            colorList.innerHTML += `
                <div class="color-swatch">
                    <div class="swatch-box" style="background: ${c}"></div>
                    ${isNeon ? '<span class="neon-flag">NEON</span>' : ''}
                    ${isBrand ? '<span class="brand-flag">✓</span>' : ''}
                    <span class="swatch-label">${c.toUpperCase()}</span>
                </div>
            `;
        });

        document.getElementById('image-stats').innerHTML = `
            <div class="item-row"><span>Assets Analisados</span><span>${analysisData.images.length}</span></div>
            <div class="item-row"><span>Marcas d'água</span><span>${analysisData.images.some(i => i.name.toLowerCase().includes('stock')) ? 'DETECTADO' : 'LIMPO'}</span></div>
        `;

        const slideResultsList = document.getElementById('slide-results-list');
        slideResultsList.innerHTML = '';

        const slidesToRender = analysisData.slides;
        const fragment = document.createDocumentFragment();

        slidesToRender.forEach((s) => {
            const hasErrors = s.errors.length > 0;
            const slideDiv = document.createElement('div');
            slideDiv.className = 'slide-item';
            slideDiv.innerHTML = `
                <div class="slide-item-header">
                    <span class="slide-number">Slide ${s.number}</span>
                    <span class="status-tag ${hasErrors ? 'status-err' : 'status-ok'}">
                        ${hasErrors ? `${s.errors.length} Ajustes Necessários` : 'Conforme'}
                    </span>
                </div>
                ${hasErrors ?
                    `<ul class="slide-errors">
                        ${s.errors.map(e => `
                            <li class="slide-error">
                                <div class="error-msg">${e.msg}</div>
                                <div class="error-fix"><b>Ação:</b> ${e.fix}</div>
                            </li>
                        `).join('')}
                    </ul>` :
                    '<p class="slide-ok">Nenhuma inconformidade detectada neste slide.</p>'}
            `;
            fragment.appendChild(slideDiv);
        });

        slideResultsList.appendChild(fragment);

        const suggestionsList = document.getElementById('suggestions-list');
        suggestionsList.innerHTML = analysisData.suggestions.length > 0
            ? analysisData.suggestions.map(s => `<li>${s}</li>`).join('')
            : '<li>Nenhuma melhoria crítica necessária.</li>';

        renderChart();
    }

    function renderFontCategory(container, title, fonts) {
        if (fonts.length === 0) return;
        container.innerHTML += `<h4 style="margin: 10px 0 5px; font-size: 14px; color: var(--text-muted)">${title}</h4>`;
        fonts.forEach(f => {
            const isOk = RULES.allowedFonts.includes(f);
            container.innerHTML += `
                <div class="item-row">
                    <span class="item-label">${f}</span>
                    <span class="status-tag ${isOk ? 'status-ok' : 'status-warn'}">
                        ${isOk ? 'OK' : 'Não Permitida'}
                    </span>
                </div>`;
        });
    }

    let myChart = null;
    function renderChart() {
        const ctx = document.getElementById('scoreChart').getContext('2d');
        if (myChart) myChart.destroy();
        myChart = new Chart(ctx, {
            type: 'radar',
            data: {
                labels: ['Tipografia', 'Hierarquia', 'Cores', 'Imagens'],
                datasets: [{
                    label: 'Pontuação',
                    data: [analysisData.score.typography, analysisData.score.hierarchy, analysisData.score.colors, analysisData.score.images],
                    backgroundColor: 'rgba(0, 79, 146, 0.2)',
                    borderColor: 'rgba(0, 79, 146, 1)',
                    borderWidth: 2
                }]
            },
            options: {
                scales: { r: { beginAtZero: true, max: 10, ticks: { stepSize: 2 } } },
                plugins: { legend: { display: false } }
            }
        });
    }
});
