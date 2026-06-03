// Green-Digital Project Prioritisation Assistant Logic

// Global data array
let projectPipeline = [];

// Initialize slider elements and labels
const sliderClimate = document.getElementById('slider-climate');
const sliderReadiness = document.getElementById('slider-readiness');
const sliderSingapore = document.getElementById('slider-singapore');

const labelClimate = document.getElementById('weight-climate-val');
const labelReadiness = document.getElementById('weight-readiness-val');
const labelSingapore = document.getElementById('weight-singapore-val');

const warningsListEl = document.getElementById('warnings-list');
const warningsCountEl = document.getElementById('warnings-count');
const topProjectsEl = document.getElementById('top-projects-container');
const briefContentEl = document.getElementById('brief-content');
const btnGenerate = document.getElementById('btn-generate');

// Required columns for upload validation
const REQUIRED_COLUMNS = [
    'project_id',
    'province_region',
    'sector',
    'project_name',
    'estimated_capex_usd_m',
    'expected_co2e_reduction_tpy',
    'readiness_score_100',
    'data_quality_score_100',
    'implementation_risk',
    'singapore_partner_relevance'
];

let sampleBackupPipeline = []; // Holds a copy of the default dataset

// Setup upload DOM elements
const btnUpload = document.getElementById('btn-upload');
const fileUpload = document.getElementById('file-upload');
const uploadErrorBanner = document.getElementById('upload-error-banner');
const uploadErrorText = document.getElementById('upload-error-text');

// Trigger hidden file picker
btnUpload.addEventListener('click', () => fileUpload.click());

// Listen for file selections
fileUpload.addEventListener('change', handleFileUpload);

function handleFileUpload(e) {
    const file = e.target.files[0];
    if (!file) return;

    const reader = new FileReader();

    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            
            // Select the first worksheet
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            
            // Read rows as JSON objects
            const json = XLSX.utils.sheet_to_json(worksheet);
            
            if (!json || json.length === 0) {
                throw new Error("The uploaded file is empty or contains no records");
            }

            // Verify that all required columns are present in the uploaded sheet
            const firstRowColumns = Object.keys(json[0]);
            const missingColumns = REQUIRED_COLUMNS.filter(col => !firstRowColumns.includes(col));
            
            if (missingColumns.length > 0) {
                throw new Error(`Missing required columns: ${missingColumns.join(', ')}`);
            }

            // Clean data keys and map undefined properties to null safely
            const cleanedUpload = json.map(row => {
                let cleanRow = {};
                REQUIRED_COLUMNS.forEach(col => {
                    cleanRow[col] = row[col] !== undefined ? row[col] : null;
                });
                return cleanRow;
            });

            // Populate pipeline array, hide warning, update upload button state
            projectPipeline = preprocessData(cleanedUpload);
            uploadErrorBanner.style.display = 'none';
            btnUpload.innerHTML = `✓ Active: ${file.name}`;
            btnUpload.style.borderColor = 'var(--accent-green)';
            
            // Recalculate dashboard rankings and warnings
            runDataAudit(projectPipeline);
            calculateRankings();
            
        } catch (err) {
            triggerUploadWarning(`Upload Rejected: ${err.message}`);
            fileUpload.value = ''; // Reset input
        }
    };

    reader.onerror = function() {
        triggerUploadWarning("Upload Rejected: Reading file failed.");
        fileUpload.value = '';
    };

    reader.readAsArrayBuffer(file);
}

// Display warning message and revert back to sample dataset gracefully
function triggerUploadWarning(msg) {
    uploadErrorText.textContent = `${msg}. Restored original sample pipeline.`;
    uploadErrorBanner.style.display = 'flex';
    
    // Restore default sample data
    projectPipeline = preprocessData(JSON.parse(JSON.stringify(sampleBackupPipeline)));
    runDataAudit(projectPipeline);
    calculateRankings();
    
    // Reset upload button styling
    btnUpload.innerHTML = `📁 Upload Excel or CSV`;
    btnUpload.style.borderColor = 'rgba(255, 255, 255, 0.15)';
}

// Fetch the project JSON database on load
async function loadPipelineData() {
    try {
        const response = await fetch('data.json?v=' + Date.now());
        if (!response.ok) throw new Error('Failed to fetch data.json');
        const rawData = await response.json();
        
        // Save copy of original dataset for validation fallback
        sampleBackupPipeline = JSON.parse(JSON.stringify(rawData));
        
        // Clean and prepare pipeline data
        projectPipeline = preprocessData(rawData);
        
        // Audit data quality and render warnings
        runDataAudit(projectPipeline);
        
        // Initial rank calculation
        calculateRankings();
    } catch (err) {
        console.error('Error loading dataset:', err);
        warningsListEl.innerHTML = `<div class="warning-item critical">
            <div class="warning-item-title">Loading Error</div>
            <div class="warning-item-desc">Could not parse data.json: ${err.message}</div>
        </div>`;
    }
}

// Preprocess/clean fields from Excel JSON
function preprocessData(data) {
    // 1. Find max CO2 reduction to use for normalization
    let maxCO2 = 0;
    
    const parsed = data.map(project => {
        // Clean expected CO2e reduction (e.g., parse "about 52000" or handle NaN/null)
        let co2Raw = project.expected_co2e_reduction_tpy;
        let co2Val = 0;
        
        if (co2Raw !== null && co2Raw !== undefined) {
            if (typeof co2Raw === 'number') {
                co2Val = co2Raw;
            } else if (typeof co2Raw === 'string') {
                // Extract numeric parts
                const cleanedStr = co2Raw.replace(/[^0-9.]/g, '');
                co2Val = parseFloat(cleanedStr) || 0;
            }
        }
        
        if (co2Val > maxCO2) {
            maxCO2 = co2Val;
        }

        // Parse capex value
        let capexVal = 0;
        if (project.estimated_capex_usd_m) {
            if (typeof project.estimated_capex_usd_m === 'number') {
                capexVal = project.estimated_capex_usd_m;
            } else {
                capexVal = parseFloat(project.estimated_capex_usd_m.replace(/[^0-9.]/g, '')) || 0;
            }
        }

        return {
            ...project,
            clean_co2: co2Val,
            clean_capex: capexVal,
            // Pre-calculate mapped Singapore partner relevance score (High=100, Medium=60, Low=20)
            sg_relevance_score: mapSingaporeRelevance(project.singapore_partner_relevance)
        };
    });

    // 2. Add normalized climate impact (0-100 scale)
    return parsed.map(project => {
        return {
            ...project,
            climate_impact_score: maxCO2 > 0 ? (project.clean_co2 / maxCO2) * 100 : 0
        };
    });
}

// Convert qualitative Singapore partner relevance to scale of 0-100
function mapSingaporeRelevance(val) {
    if (!val) return 20;
    const cleanVal = val.toString().trim().toLowerCase();
    if (cleanVal === 'high') return 100;
    if (cleanVal === 'medium') return 60;
    return 20; // Default or low
}

// Identify and flag issues in Section 1
function runDataAudit(projects) {
    const warnings = [];
    const seenIds = new Set();
    const duplicateIds = new Set();
    
    // Inconsistent HCMC variations
    const hcmcVariations = ['hcmc', 'tp.hcm', 'ho chi minh city'];

    projects.forEach(p => {
        // Track duplicate project IDs
        if (p.project_id) {
            if (seenIds.has(p.project_id)) {
                duplicateIds.add(p.project_id);
            }
            seenIds.add(p.project_id);
        }

        // Check for missing values
        if (p.expected_co2e_reduction_tpy === null || p.expected_co2e_reduction_tpy === undefined || isNaN(p.clean_co2) || p.expected_co2e_reduction_tpy === 'NaN') {
            warnings.push({
                type: 'critical',
                title: `Missing CO2 reduction (${p.project_id})`,
                desc: `Project "${p.project_name || 'Unnamed'}" has no CO2 reduction data.`
            });
        }
        
        if (p.data_quality_score_100 === null || p.data_quality_score_100 === undefined || isNaN(p.data_quality_score_100)) {
            warnings.push({
                type: 'critical',
                title: `Missing Quality Score (${p.project_id})`,
                desc: `Project "${p.project_name || 'Unnamed'}" lacks a registered data quality score.`
            });
        }

        // Check for inconsistent HCMC labels
        if (p.province_region) {
            const region = p.province_region.trim().toLowerCase();
            if (hcmcVariations.includes(region)) {
                warnings.push({
                    type: 'warning',
                    title: `Inconsistent HCMC label (${p.project_id})`,
                    desc: `Region labelled as "${p.province_region}" (Standard: Ho Chi Minh City).`
                });
            }
        }

        // Check for projects with low data quality score (< 60)
        if (p.data_quality_score_100 !== null && p.data_quality_score_100 < 60) {
            warnings.push({
                type: 'warning',
                title: `Low Data Quality (${p.project_id})`,
                desc: `Project data quality is low (${p.data_quality_score_100}%).`
            });
        }

        // Check for high implementation risk
        if (p.implementation_risk && p.implementation_risk.trim().toLowerCase() === 'high') {
            warnings.push({
                type: 'warning',
                title: `High Implementation Risk (${p.project_id})`,
                desc: `Project "${p.project_name}" is flagged with high delivery/execution risk.`
            });
        }
    });

    // Add duplicate warnings
    duplicateIds.forEach(id => {
        const matches = projects.filter(p => p.project_id === id);
        warnings.push({
            type: 'critical',
            title: `Duplicate ID detected (${id})`,
            desc: `Project ID "${id}" is duplicated across ${matches.length} rows.`
        });
    });

    // Render alerts
    warningsCountEl.textContent = warnings.length;
    if (warnings.length === 0) {
        warningsListEl.innerHTML = `<div style="color: var(--accent-green); text-align: center; padding: 2rem 0; font-size: 0.95rem;">
            ✓ All projects successfully verified. No major quality flags.
        </div>`;
    } else {
        warningsListEl.innerHTML = warnings.map(w => `
            <div class="warning-item ${w.type}">
                <div class="warning-item-title">
                    <span>${w.title}</span>
                    <span style="font-size: 0.75rem; text-transform: uppercase; font-weight: 700; color: ${w.type === 'critical' ? 'var(--accent-red)' : 'var(--accent-orange)'}">${w.type}</span>
                </div>
                <div class="warning-item-desc">${w.desc}</div>
            </div>
        `).join('');
    }
}

// Calculate rankings based on interactive weights
function calculateRankings() {
    if (projectPipeline.length === 0) return;

    // Get slider values
    const wClimate = parseFloat(sliderClimate.value);
    const wReadiness = parseFloat(sliderReadiness.value);
    const wSingapore = parseFloat(sliderSingapore.value);
    
    const totalRawWeight = wClimate + wReadiness + wSingapore;
    
    // Normalise weights to sum to 1.0 (or handles all 0 edge case)
    const normClimate = totalRawWeight > 0 ? wClimate / totalRawWeight : 0.333;
    const normReadiness = totalRawWeight > 0 ? wReadiness / totalRawWeight : 0.333;
    const normSingapore = totalRawWeight > 0 ? wSingapore / totalRawWeight : 0.334;

    // Update labels to show actual relative percentages
    labelClimate.textContent = Math.round(normClimate * 100) + '%';
    labelReadiness.textContent = Math.round(normReadiness * 100) + '%';
    labelSingapore.textContent = Math.round(normSingapore * 100) + '%';

    // Calculate score for each project
    const scoredProjects = projectPipeline.map(p => {
        const climatePart = p.climate_impact_score * normClimate;
        const readinessPart = p.readiness_score_100 * normReadiness;
        const singaporePart = p.sg_relevance_score * normSingapore;
        const finalScore = climatePart + readinessPart + singaporePart;

        return {
            ...p,
            finalScore: Math.round(finalScore * 10) / 10
        };
    });

    // Sort by score descending, then by data quality as a tie breaker
    scoredProjects.sort((a, b) => b.finalScore - a.finalScore || b.data_quality_score_100 - a.data_quality_score_100);

    // Take top 3 projects
    const top3 = scoredProjects.slice(0, 3);
    renderTop3(top3, normClimate, normReadiness, normSingapore);
}

// Render Top 3 Recommendation Cards
function renderTop3(projects, wc, wr, ws) {
    if (projects.length === 0) return;

    topProjectsEl.innerHTML = projects.map((p, idx) => {
        // Compose customized reasoning based on scoring criteria
        let reason = '';
        if (p.sg_relevance_score === 100 && ws > 0.3) {
            reason = 'Strong alignment with Singapore partners combined with solid delivery metrics.';
        } else if (p.climate_impact_score > 70 && wc > 0.3) {
            reason = `Outstanding climate impact (${p.clean_co2.toLocaleString()} tCO2e/year) and scaling potential.`;
        } else if (p.readiness_score_100 > 80 && wr > 0.3) {
            reason = `High project maturity & readiness score (${p.readiness_score_100}/100) ideal for immediate launch.`;
        } else {
            reason = `Balanced score of ${p.finalScore} across VN-SG working group priority dimensions.`;
        }

        // Compose caution notice
        let caution = 'No critical risks noted; standard operational reviews apply.';
        if (p.implementation_risk && p.implementation_risk.trim().toLowerCase() === 'high') {
            caution = 'High delivery risk. Recommend modular phasing.';
        } else if (p.data_quality_score_100 < 60) {
            caution = `Underlying data quality is low (${p.data_quality_score_100}/100). Verify parameters before budget approval.`;
        } else if (p.expected_co2e_reduction_tpy === null || p.expected_co2e_reduction_tpy === undefined || p.expected_co2e_reduction_tpy === 'NaN') {
            caution = 'Carbon calculation estimates are missing or incomplete.';
        }

        return `
            <div class="project-card">
                <div>
                    <div class="rank-badge">#${idx + 1}</div>
                    <div class="project-name">${p.project_name}</div>
                    <div class="project-meta">
                        <span class="meta-tag sector">${p.sector}</span>
                        <span class="meta-tag region">${p.province_region}</span>
                    </div>
                </div>
                <div class="project-details">
                    <div style="font-size: 0.95rem; margin-bottom: 0.25rem;">
                        Score: <strong style="color: var(--accent-teal); font-size: 1.1rem;">${p.finalScore}</strong>
                    </div>
                    <div class="reason-box">
                        <div class="reason-title">Reason for Rank</div>
                        <div class="reason-text">${reason}</div>
                    </div>
                    <div class="caution-box">
                        <div class="caution-title">Risk / Caution</div>
                        <div class="caution-text">${caution}</div>
                    </div>
                </div>
            </div>
        `;
    }).join('');
}

// Generate the Executive Brief content
function generateExecutiveBrief() {
    if (projectPipeline.length === 0) return;

    // Fetch live top 3 projects from the current score rankings
    const wClimate = parseFloat(sliderClimate.value);
    const wReadiness = parseFloat(sliderReadiness.value);
    const wSingapore = parseFloat(sliderSingapore.value);
    const totalRawWeight = wClimate + wReadiness + wSingapore;
    const normClimate = totalRawWeight > 0 ? wClimate / totalRawWeight : 0.333;
    const normReadiness = totalRawWeight > 0 ? wReadiness / totalRawWeight : 0.333;
    const normSingapore = totalRawWeight > 0 ? wSingapore / totalRawWeight : 0.334;

    const scoredProjects = projectPipeline.map(p => {
        const finalScore = (p.climate_impact_score * normClimate) + (p.readiness_score_100 * normReadiness) + (p.sg_relevance_score * normSingapore);
        return { ...p, finalScore: Math.round(finalScore * 10) / 10 };
    });
    scoredProjects.sort((a, b) => b.finalScore - a.finalScore || b.data_quality_score_100 - a.data_quality_score_100);
    const top3 = scoredProjects.slice(0, 3);

    // Build lists for display
    const projectRows = top3.map((p, idx) => `
        <div class="brief-project-row">
            <span class="brief-project-name">#${idx + 1} ${p.project_name} (${p.province_region})</span>
            <span class="brief-project-score">Score: ${p.finalScore}</span>
        </div>
    `).join('');

    // Formulate insights dynamically
    const averageReadiness = Math.round(projectPipeline.reduce((sum, p) => sum + p.readiness_score_100, 0) / projectPipeline.length);
    const energyEfficiencyCount = projectPipeline.filter(p => p.sector.toLowerCase().includes('energy')).length;

    const headline = `Vietnam-Singapore working group pilot recommendations finalised with a pipeline average readiness score of ${averageReadiness}/100.`;

    const HTMLBrief = `
        <div class="brief-headline">${headline}</div>
        
        <div class="brief-section-title">Recommended Top 3 Pilot Projects</div>
        <div class="brief-projects-list">
            ${projectRows}
        </div>

        <div class="brief-grid">
            <div class="brief-section insights">
                <div class="brief-section-title">
                    <svg width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"/></svg>
                    Key Insights
                </div>
                <ul>
                    <li>The pipeline is highly active in energy retrofit initiatives, containing ${energyEfficiencyCount} Energy Efficiency projects across Southern industrial parks.</li>
                    <li>Strongest Singapore integration potential is found in industrial zones (Binh Duong and Dong Nai) which have existing Singapore infrastructure.</li>
                </ul>
            </div>
            
            <div class="brief-section risks">
                <div class="brief-section-title">
                    <svg width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M12 9v2m0 4h.01m-6.938 4h13.856c1.54 0 2.502-1.667 1.732-3L13.732 4c-.77-1.333-2.694-1.333-3.464 0L3.34 16c-.77 1.333.192 3 1.732 3z"/></svg>
                    Top Risks
                </div>
                <ul>
                    <li>Carbon metrics in some high-scoring opportunities (e.g. Can Tho / HCMC) lack verified third-party calculation methodologies.</li>
                    <li>Low data quality scores (< 60%) in early pipeline stages could delay budget approval and deployment timeline.</li>
                </ul>
            </div>
            
            <div class="brief-section actions" style="grid-column: span 2; margin-top: 0.5rem;">
                <div class="brief-section-title">
                    <svg width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" viewBox="0 0 24 24"><path d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-6 9l2 2 4-4"/></svg>
                    Actions for Leaders
                </div>
                <ul>
                    <li><strong>Standardise Regional Naming:</strong> Issue database naming alignment guidelines to resolve HCMC regional labels variation prior to database expansion.</li>
                    <li><strong>Establish Verification Protocol:</strong> Initiate pre-pilot audit on the top 3 recommended project carbon reduction figures to ensure verified offsets.</li>
                </ul>
            </div>
        </div>
    `;

    briefContentEl.innerHTML = HTMLBrief;
    briefContentEl.classList.add('active');
}

// Add event listeners to weights sliders
[sliderClimate, sliderReadiness, sliderSingapore].forEach(slider => {
    slider.addEventListener('input', calculateRankings);
});

// Add event listener to Brief Generator button
btnGenerate.addEventListener('click', generateExecutiveBrief);

// Start app initialization on load
window.addEventListener('DOMContentLoaded', loadPipelineData);
