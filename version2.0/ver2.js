// --- NEW: Global variables for search functionality ---
let fullSystemData = []; // To store the complete, original system data
let debounceTimer;       // For search input debouncing

// --- Existing Global Variables ---
let selectedInfoCode = '';
let selectedInfoVariant = '';
let selectedSystemCode = '';  // e.g., "21"
let selectedSubsystemCode = ''; // e.g., "10" (cleaned from "-10")


// --- Utility and DOCX Functions (Retained) ---

function setDefaultOption(select, text = "Select...") {
    select.innerHTML = '';
    const defaultOption = document.createElement("option");
    defaultOption.value = "";
    defaultOption.disabled = true;
    defaultOption.selected = true;
    defaultOption.textContent = text;
    select.appendChild(defaultOption);
}

function renderDownloadButtons(dmCodes) {
    const container = document.getElementById("downloadButtons");
    container.innerHTML = '';

    dmCodes.forEach(code => {
        const unit = code.split("-")[3].substring(0, 2);
        const btn = document.createElement("button");
        btn.textContent = `Download DMCode for Unit ${unit}`;
        btn.style.margin = "5px";
        
        if (typeof generateDMDoc === 'function') {
          btn.addEventListener("click", () => generateDMDoc([code], `${code}.docx`));
        } else {
          btn.addEventListener("click", () => console.error("generateDMDoc function not available."));
        }
        container.appendChild(btn);
    });

    const allBtn = document.getElementById("downloadAllBtn");
    if (allBtn) {
        allBtn.disabled = dmCodes.length <= 1;
        allBtn.onclick = () => {
          dmCodes.forEach(code => generateDMDoc([code], `${code}.docx`));
        };
    }
}

function generateDMDoc(dmCodes, fileName = "DMCode.docx") {
    const { Document, Packer, Paragraph } = window.docx;
    const doc = new Document({
        sections: [
            {
                properties: {},
                children: dmCodes.map(code => new Paragraph(code))
            }
        ]
    });
    Packer.toBlob(doc).then(blob => {
        saveAs(blob, fileName);
        console.log("✅ Word document downloaded:", fileName);
    });
}

function highlight(text, query) {
    if (!query || !text) return text;
    const queryRegex = new RegExp(query.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&'), 'gi');
    return text.replace(queryRegex, match => `<span class="highlight">${match}</span>`);
}

// --- CORE: Tree Item Rendering (Handles all formats via common keys) ---
function createTreeItem(data, level, query = '') {
    const item = document.createElement('div');
    item.className = `tree-item ${level}`;

    const icon = document.createElement('span');
    icon.className = 'expand-icon';

    const text = document.createElement('span');
    
    let code, title, definition;
    
    // Map data keys from the transformed/original structures
    if (level === 'group') {
        code = data.system_id || data.system_letter; 
        title = data.system_title || data.system_id;
        definition = '';
    } else if (level === 'system') {
        code = data.system_code || data.System;
        title = data.title || data.Title;
        definition = data.definition || data.Definition || '';
    } else if (level === 'subsystem') {
        code = data.subsystem_code || data.Subsystem;
        title = data.title || data.Title;
        definition = data.definition || data.Definition || data.description || '';
    }

    const label = `${code} - ${title}`;
    
    if (query) {
        text.innerHTML = highlight(label, query);
    } else {
        text.textContent = label;
    }
    
    item.title = definition; 
    

    item.appendChild(icon);
    item.appendChild(text);

    item.dataset.code = code;
    item.dataset.title = title;
    item.dataset.level = level;

    return item;
}

// --- CORE: Tree Building (Uses common keys: system_id/tables/subsystems) ---
function buildTree(data, query = '') {
    const treeContainer = document.getElementById('systemTree');
    treeContainer.innerHTML = ''; 

    if (data.length === 0 && query) {
        treeContainer.innerHTML = `<div class="info-message">No results found for "${query}"</div>`;
        return;
    } else if (data.length === 0) {
        treeContainer.innerHTML = `<div class="info-message">Select a data source to load the hierarchy.</div>`;
        return;
    }

    data.forEach(group => {
        const groupItem = createTreeItem(group, 'group', query);
        groupItem.dataset.groupCode = group.system_id || group.system_letter;
        
        // Use 'tables' or 'subsystems' array, depending on the transformed data structure
        const childrenKey = group.tables ? 'tables' : 'subsystems';
        const hasChildren = group[childrenKey] && group[childrenKey].length > 0;
        
        groupItem.classList.add(query && hasChildren ? 'expanded' : (hasChildren ? 'collapsed' : 'leaf'));

        groupItem.addEventListener('click', (e) => {
            e.stopPropagation();
            if (hasChildren) {
                toggleExpand(groupItem, group);
            }
        });

        treeContainer.appendChild(groupItem);

        if (query && hasChildren) {
            renderChildren(groupItem, group, query);
        }
    });
}

// --- CORE: Recursive Child Renderer ---
function renderChildren(parentItem, data, query = '') {
    const level = parentItem.dataset.level;

    const systems = data.tables || data.subsystems; // 'tables' for ATA-like, 'subsystems' for GSV-like
    
    // Logic for Group -> System
    if (level === 'group' && systems) {
        systems.forEach(system => {
            const sysItem = createTreeItem(system, 'system', query);
            sysItem.dataset.groupCode = parentItem.dataset.groupCode;
            sysItem.dataset.systemCode = system.system_code || system.System;
            sysItem.dataset.fullCode = system.system_code || system.System; 
            
            // Use 'subsystems' or 'sub_subsystems'
            const subs = system.subsystems || system.sub_subsystems; 
            const hasSub = subs && subs.length > 0;
            
            sysItem.classList.add(query && hasSub ? 'expanded' : (hasSub ? 'collapsed' : 'leaf'));

            sysItem.addEventListener('click', (e) => {
                e.stopPropagation();
                if (hasSub) {
                    toggleExpand(sysItem, system);
                } else {
                    selectSystem(sysItem);
                }
            });
            
            parentItem.parentNode.insertBefore(sysItem, parentItem.nextSibling);

            if (query && hasSub) {
                renderChildren(sysItem, system, query);
            }
        });
    } 
    // Logic for System -> Subsystem
    else if (level === 'system' && systems) {
        systems.forEach(sub => {
            const subItem = createTreeItem(sub, 'subsystem', query);
            subItem.dataset.groupCode = parentItem.dataset.groupCode;
            subItem.dataset.systemCode = parentItem.dataset.systemCode;
            
            // Clean and set subsystem code (e.g., "-10" -> "10")
            const rawSubCode = sub.subsystem_code || sub.Subsystem;
            const cleanedSubCode = rawSubCode.replace('-', '').replace(' thru -90', '');

            subItem.dataset.subsystemCode = cleanedSubCode;
            subItem.dataset.fullCode = parentItem.dataset.systemCode + rawSubCode.replace(' thru -90', ''); 
            subItem.classList.add('leaf');

            subItem.addEventListener('click', (e) => {
                e.stopPropagation();
                selectSystem(subItem);
            });
            parentItem.parentNode.insertBefore(subItem, parentItem.nextSibling);
        });
    }
}


function toggleExpand(item, data) {
    const isExpanded = item.classList.contains('expanded');
    if (isExpanded) {
        item.classList.remove('expanded');
        item.classList.add('collapsed');
        let next = item.nextElementSibling;
        const currentLevel = item.dataset.level;

        while (next) {
            const nextLevel = next.dataset.level;
            if (nextLevel === currentLevel || (currentLevel === 'system' && nextLevel === 'group')) break;
            
            const toRemove = next;
            next = next.nextElementSibling;
            toRemove.remove();
        }
    } else {
        item.classList.remove('collapsed');
        item.classList.add('expanded');
        renderChildren(item, data, ''); 
    }
}

function selectSystem(item) {
    document.querySelectorAll('.tree-item.selected').forEach(el => el.classList.remove('selected'));
    item.classList.add('selected');

    selectedSystemCode = item.dataset.systemCode;
    
    if (item.dataset.level === 'subsystem') {
        selectedSubsystemCode = item.dataset.subsystemCode;
    } else {
        selectedSubsystemCode = '00'; 
    }
    
    const display = document.getElementById('selectedSystemDisplay');
    const text = document.getElementById('selectedSystemText');
    text.textContent = `${item.dataset.fullCode} - ${item.dataset.title}`;
    display.style.display = 'block';
    updateResult();
}


// --- CORE: Search Logic (Uses standard property names) ---
function handleSystemSearch() {
    const searchInput = document.getElementById('system-search-input');
    const query = searchInput.value.trim().toLowerCase();

    if (!query) {
        buildTree(fullSystemData);
        return;
    }
    
    if (fullSystemData.length === 0) {
        return;
    }

    const filteredResults = [];

    fullSystemData.forEach(group => {
        // Map to common key names for search
        const groupID = group.system_id || group.system_letter || '';
        const groupTitle = group.system_title || group.system_id || '';
        const systemsKey = group.tables ? 'tables' : 'subsystems'; 

        // 1. Check if Group matches
        const groupMatch = groupID.toLowerCase().includes(query) || groupTitle.toLowerCase().includes(query);
        const matchingSystems = [];

        if (group[systemsKey]) {
            group[systemsKey].forEach(system => {
                // Map system properties
                const sysCode = system.system_code || system.System || '';
                const sysTitle = system.title || system.Title || '';
                const sysDef = system.definition || system.Definition || '';

                // 2. Check if System matches
                const systemMatch = sysCode.toLowerCase().includes(query) || sysTitle.toLowerCase().includes(query) || sysDef.toLowerCase().includes(query);
                
                // Map subsystem properties
                const subsKey = system.subsystems ? 'subsystems' : 'sub_subsystems';
                const subs = system[subsKey];
                
                const matchingSubsystems = [];

                if (subs) {
                    subs.forEach(subsystem => {
                        const subCode = subsystem.subsystem_code || subsystem.Subsystem || '';
                        const subTitle = subsystem.title || subsystem.Title || '';
                        const subDef = subsystem.definition || subsystem.Definition || subsystem.description || '';

                        // 3. Check if Subsystem matches
                        const subsystemMatch = subCode.toLowerCase().includes(query) || subTitle.toLowerCase().includes(query) || subDef.toLowerCase().includes(query);
                        if (subsystemMatch) {
                            matchingSubsystems.push(subsystem);
                        }
                    });
                }
                
                if (systemMatch || matchingSubsystems.length > 0) {
                    const matchingSystem = {
                        ...system,
                        // Preserve all children if system matched, otherwise only matching children
                        [subsKey]: systemMatch ? subs : matchingSubsystems
                    };
                    // Ensure code and title are present after destructuring
                    matchingSystem.system_code = sysCode;
                    matchingSystem.title = sysTitle;
                    matchingSystems.push(matchingSystem);
                }
            });
        }

        if (groupMatch || matchingSystems.length > 0) {
            const matchingGroup = {
                ...group,
                system_id: groupID, // Ensure IDs are carried through
                system_letter: groupID,
                system_title: groupTitle,
                [systemsKey]: groupMatch ? group[systemsKey] : matchingSystems
            };
            filteredResults.push(matchingGroup);
        }
    });
    
    buildTree(filteredResults, query);
}

// --- DMCode Logic (Retained) ---
function updateResult() {
    const subSubSystemInput = document.getElementById("subSubSystemInput");
    const modelInput = document.getElementById("modelInput");
    const sdcInput = document.getElementById("sdcInput");
    const dmvInput = document.getElementById("dmvInput");
    const unitCountInput = document.getElementById("unitCountInput");
    const dmCodeResult = document.getElementById("dmCodeResult");
    
    const model = modelInput.value.trim();
    const sdc = sdcInput.value.trim();
    const subsub = subSubSystemInput.value.trim();
    const subSubSystemCode = /^[0-9]$/.test(subsub) ? subsub : '0';

    if (!selectedSystemCode) {
        dmCodeResult.textContent = '';
        renderDownloadButtons([]);
        return;
    }
    
    // System code (e.g., "21") - Subsystem code (e.g., "10") - Sub-subsystem code (e.g., "0")
    const combinedSystemCode = `${selectedSystemCode}-${selectedSubsystemCode}`; 

    const dmvCode = dmvInput.value.trim();
    const unitCount = parseInt(unitCountInput.value) || 0;

    if (!model || !sdc || dmvCode.length > 1) {
        dmCodeResult.textContent = '';
        renderDownloadButtons([]);
        return;
    }

    const codes = [];
    const itemLocationCode = "D";

    // Determine the info code segment (IC/IV)
    const infoCodeSegment = selectedInfoCode 
      ? `${selectedInfoCode}${selectedInfoVariant}`
      : `000`; // Default to '000' if no info code is selected

    if (unitCount <= 0) {
        // Single unit 00
        const unitCode = "00";
        const dcInput = document.querySelector(`#dcTable input[data-unit="0"]`);
        let dcCode = dcInput ? dcInput.value.trim() : "";
        if (!dcCode || dcCode.length > 2) dcCode = "00";
        
        const base = `${model}-${sdc}-${combinedSystemCode}-${unitCode}-${dcCode}${dmvCode}`;
        const full = `${base}-${infoCodeSegment}-${itemLocationCode}`;
        codes.push(full);
    } else {
        // Multiple units starting from 01
        for (let i = 1; i <= unitCount; i++) {
            const unitCode = String(i).padStart(2, '0');
            const dcInput = document.querySelector(`#dcTable input[data-unit="${i}"]`);
            let dcCode = dcInput ? dcInput.value.trim() : "";
            if (!dcCode || dcCode.length > 2) dcCode = "00";
            
            const base = `${model}-${sdc}-${combinedSystemCode}-${unitCode}-${dcCode}-${dmvCode}`;
            const full = `${base}-${infoCodeSegment}-${itemLocationCode}`;
            codes.push(full);
        }
    }

    dmCodeResult.innerHTML = codes.map(code => `<div>${code}</div>`).join('\n');
    renderDownloadButtons(codes);
}

function updateDcTable() {
    const unitCountInput = document.getElementById("unitCountInput");
    const unitCount = parseInt(unitCountInput.value);
    const dcTableBody = document.querySelector("#dcTable tbody");
    dcTableBody.innerHTML = "";
    
    // Single-unit mode (00)
    if (isNaN(unitCount) || unitCount <= 0) {
        const row = document.createElement("tr");

        const unitCell = document.createElement("td");
        unitCell.textContent = "00";

        const dcInputCell = document.createElement("td");
        const dcInput = document.createElement("input");
        dcInput.type = "text";
        dcInput.maxLength = 2;
        dcInput.dataset.unit = 0;
        dcInput.placeholder = "e.g., 12";
        dcInput.addEventListener("input", updateResult);

        dcInputCell.appendChild(dcInput);
        row.appendChild(unitCell);
        row.appendChild(dcInputCell);
        dcTableBody.appendChild(row);
    } else {
        // Multi-unit mode (01 to N)
        for (let i = 1; i <= unitCount; i++) {
            const row = document.createElement("tr");

            const unitCell = document.createElement("td");
            unitCell.textContent = String(i).padStart(2, '0');

            const dcInputCell = document.createElement("td");
            const dcInput = document.createElement("input");
            dcInput.type = "text";
            dcInput.maxLength = 2;
            dcInput.dataset.unit = i;
            dcInput.placeholder = "e.g., 12";
            dcInput.addEventListener("input", updateResult);

            dcInputCell.appendChild(dcInput);
            row.appendChild(unitCell);
            row.appendChild(dcInputCell);
            dcTableBody.appendChild(row);
        }
    }
}


// --- DATA TRANSFORMATION FUNCTIONS ---

/**
 * Transforms the Legacy/Generic JSON structure ({ "system_id = 00": [...] })
 * into the ATA-like structure ({ system_id: "...", tables: [...] })
 * @param {object} rawData The raw JSON object from the file.
 * @returns {Array} The transformed array structure.
 */
function transformLegacyGeneralData(rawData) {
    const topKey = Object.keys(rawData)[0];
    const systemsArray = rawData[topKey];
    
    // Create one single top-level group to hold all systems
    const transformedGroup = {
        system_id: topKey.replace('=', '').trim().replace(/_/g, ' '),
        tables: []
    };

    systemsArray.forEach(system => {
        const transformedSystem = {
            system_code: system.System,
            title: system.Title,
            definition: system.Definition,
            subsystems: []
        };

        if (system.Subsystems) {
            system.Subsystems.forEach(sub => {
                let subCode = sub.Subsystem;
                
                // Handle ranges like "-60 thru -80"
                if (subCode && subCode.includes('thru')) {
                    subCode = subCode.split(' ')[0];
                } else if (subCode === '00' && system.System !== '05') { // Fix for System 05, Subsystem 80 edge case
                    subCode = '-00'; // Ensure it has a hyphen for consistency if code is just '00'
                }
                
                transformedSystem.subsystems.push({
                    subsystem_code: subCode, 
                    title: sub.Title,
                    definition: sub.Definition
                });
            });
        }
        
        transformedGroup.tables.push(transformedSystem);
    });

    return [transformedGroup]; 
}

/**
 * Transforms the GSV JSON structure (system_letter/subsystems/sub_subsystems)
 * into the ATA-like structure (system_id/tables/subsystems)
 * @param {Array} rawData The raw JSON array from the file (e.g., gsv.json).
 * @returns {Array} The transformed array structure.
 */
function transformGSVData(rawData) {
    return rawData.map(group => {
        return {
            system_id: group.system_letter,
            system_title: group.system_title,
            tables: group.subsystems.map(system => {
                return {
                    system_code: system.system_code,
                    title: system.title,
                    definition: system.definition || '',
                    subsystems: system.sub_subsystems.map(sub => ({
                        subsystem_code: sub.subsystem_code,
                        title: sub.title,
                        definition: sub.definition || sub.description || ''
                    }))
                };
            })
        };
    });
}

/**
 * Transforms the Legacy Support JSON structure ({ System_categories: [...] })
 * into the ATA-like structure (system_id/tables/subsystems)
 * NOTE: This structure is different as it's only two levels deep (A->AA), so it only populates 'system_id' and 'tables'.
 * @param {object} rawData The raw JSON object from the file.
 * @returns {Array} The transformed array structure.
 */
function transformLegacySupportData(rawData) {
    if (!rawData || !rawData.System_categories) return [];
    
    return rawData.System_categories.map(group => {
        return {
            system_id: group.System,
            system_title: group.Title,
            // Subsystems are treated as 'systems' (tables) in the output for a simpler 2-level display
            tables: group.Subsystems.map(system => ({
                system_code: system.System,
                title: system.Title,
                definition: system.Definition,
                subsystems: [] // No third level in this data structure
            }))
        };
    });
}

// --- FILE LOADER AND DISPATCHER ---

function loadSystemData(filename) {
    if (!filename || filename === '') return;

    // Prepend 'data/' since files are in the data folder
    const filePath = 'data2/' + filename; 

    const treeContainer = document.getElementById('systemTree');
    treeContainer.innerHTML = '<div class="info-message">Loading data...</div>';
    
    document.getElementById('selectedSystemDisplay').style.display = 'none';
    selectedSystemCode = '';
    selectedSubsystemCode = '';
    updateResult();

    fetch(filePath)
        .then(res => {
            if (!res.ok) throw new Error(`Network response was not ok for ${filename}`);
            return res.json();
        })
        .then(data => {
            // Dispatch to the correct transformation based on filename
            if (filename === 'Maintained SNS - Generic.json' || filename === 'maintained_sns_ordanance.json') {
                data = transformLegacyGeneralData(data);
            } else if (filename === 'gsv.json') {
                data = transformGSVData(data);
            } else if (filename === 'maintained_sns_support.json') {
                 data = transformLegacySupportData(data);
            }
            // Files like 'general_air_vehicles.json' (ATA) and 
            // 'Maintained SNS - General communications.json' (ATA-like) 
            // are already in the correct array of objects format.
            
            fullSystemData = data; 
            buildTree(fullSystemData); 
            
            document.getElementById('system-search-input').value = '';
        })
        .catch(err => {
            console.error(`Error loading ${filename}:`, err);
            treeContainer.innerHTML = `<div class="error-message">Error loading ${filename}. Check console and file path (expected: data/${filename}).</div>`;
            fullSystemData = []; 
            updateResult();
        });
}


// --- MAIN EXECUTION BLOCK ---

document.addEventListener('DOMContentLoaded', () => {
    
    // --- Global Input Element Setup ---
    const subSubSystemInput = document.getElementById("subSubSystemInput");
    const modelInput = document.getElementById("modelInput");
    const sdcInput = document.getElementById("sdcInput");
    const dmvInput = document.getElementById("dmvInput");
    const unitCountInput = document.getElementById("unitCountInput");
    
    window.updateResult = updateResult;
    
    // 1. Setup Data Source Selector (from HTML dropdown)
    const jsonSelector = document.getElementById('jsonSelector');

    if (jsonSelector) {
        jsonSelector.addEventListener('change', (e) => {
            const selectedFile = e.target.value;
            loadSystemData(selectedFile);
        });
        
        // Load default option if one is pre-selected in HTML
        if (jsonSelector.value && jsonSelector.value !== "") {
            loadSystemData(jsonSelector.value);
        } else {
            // Initial render of empty tree with instructions
             buildTree([]);
        }
    }


    // 2. Setup System Search listener
    const systemSearchInput = document.getElementById('system-search-input');
    if (systemSearchInput) {
        systemSearchInput.addEventListener('input', () => {
            clearTimeout(debounceTimer);
            debounceTimer = setTimeout(handleSystemSearch, 250);
        });
    }

    // 3. Setup DMCode Input listeners
    [subSubSystemInput, modelInput, sdcInput, dmvInput, unitCountInput].forEach(el => {
        if (el) {
            el.addEventListener("change", () => {
                updateDcTable();
                updateResult();
            });
            el.addEventListener("input", () => {
                if (el === unitCountInput) updateDcTable();
                updateResult();
            });
        }
    });

    const variantInput = document.getElementById("infoCodeVariantInput");
    if (variantInput) {
        variantInput.addEventListener("input", () => {
            selectedInfoVariant = variantInput.value.trim();
            updateResult();
        });
    }

    // Initialize the DC table
    updateDcTable();


    // 4. Load Info Codes (Independent load)
    fetch('data/info_codes.json')
        .then(res => res.json())
        .then(infoCodes => {
            const searchInput = document.getElementById("infoCodeSearch");
            const resultsTable = document.querySelector('#infoCodeResults tbody');
            const fullTable = document.getElementById("infoCodeResults");
            const selectedInfoDisplay = document.getElementById("selectedInfoCodeDisplay");

            function renderInfoCodeResults(data) {
                if (!data.length) {
                    fullTable.style.display = "table";
                    resultsTable.innerHTML = "<tr><td colspan='3'>No results found</td></tr>";
                    return;
                }
                fullTable.style.display = "table";
                resultsTable.innerHTML = "";

                data.forEach(entry => {
                    const row = document.createElement("tr");
                    row.innerHTML = `
                        <td>${entry.code}</td>
                        <td>${entry.type}</td>
                        <td>${entry.title}</td>`;
                    row.style.cursor = "pointer";

                    row.addEventListener("click", () => {
                        selectedInfoCode = entry.code;
                        selectedInfoDisplay.textContent = `Selected Info Code: ${selectedInfoCode}${selectedInfoVariant}`;
                        selectedInfoDisplay.style.display = 'block';
                        updateResult();
                    });
                    resultsTable.appendChild(row);
                });
            }

            if (searchInput) {
                searchInput.addEventListener("input", e => {
                    const query = e.target.value.toLowerCase().trim();
                    if (!query) {
                        fullTable.style.display = "none";
                        return;
                    }
                    const results = infoCodes.filter(entry =>
                        entry.code.toLowerCase().includes(query) ||
                        entry.type.toLowerCase().includes(query) ||
                        entry.title.toLowerCase().includes(query)
                    );
                    renderInfoCodeResults(results);
                });
            }
        })
        .catch(err => {
            console.error('Error loading info_codes.json:', err);
        });
});