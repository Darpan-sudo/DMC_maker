// --- NEW: Global variables for search functionality ---
let fullSystemData = []; // To store the complete, original system data
let debounceTimer;       // For search input debouncing

// --- Existing Global Variables ---
let selectedInfoCode = '';
let selectedInfoVariant = '';
let selectedSystemCode = '';
let selectedSubsystemCode = '';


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
    const unit = code.split("_")[4];
    const btn = document.createElement("button");
    btn.textContent = `Download DMCode for Unit ${unit}`;
    btn.style.margin = "5px";
    btn.addEventListener("click", () => generateDMDoc([code], `${code}.docx`));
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

// --- NEW: Helper function to highlight search results ---
function highlight(text, query) {
    if (!query || !text) return text;
    // Create a RegExp for the query to perform case-insensitive and global highlighting
    const queryRegex = new RegExp(query.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&'), 'gi');
    return text.replace(queryRegex, match => `<span class="highlight">${match}</span>`);
}


// --- MODIFIED: createTreeItem now accepts a query for highlighting ---
function createTreeItem(data, level, query = '') {
  const item = document.createElement('div');
  item.className = `tree-item ${level}`;

  const icon = document.createElement('span');
  icon.className = 'expand-icon';

  const text = document.createElement('span');
  const label = `${data.code} - ${data.title}`;
  // Use innerHTML for highlighting, otherwise use textContent for safety/performance
  if (query) {
      text.innerHTML = highlight(label, query);
  } else {
      text.textContent = label;
  }

  item.appendChild(icon);
  item.appendChild(text);

  item.dataset.code = data.code;
  item.dataset.title = data.title;
  item.dataset.level = level;

  return item;
}

// --- MODIFIED: buildTree now accepts data to render and a query for highlighting ---
function buildTree(data, query = '') {
  const treeContainer = document.getElementById('systemTree');
  treeContainer.innerHTML = ''; // Clear previous tree

  if (data.length === 0 && query) {
      treeContainer.innerHTML = `<div class="info-message">No results found for "${query}"</div>`;
      return;
  }

  data.forEach(group => {
    // Pass the query to createTreeItem for highlighting
    const groupItem = createTreeItem(group, 'group', query);
    groupItem.dataset.fullCode = group.code;
    const hasChildren = group.systems && group.systems.length > 0;
    
    // If searching, expand all results. Otherwise, keep them collapsed.
    groupItem.classList.add(query ? 'expanded' : 'collapsed');

    groupItem.addEventListener('click', (e) => {
      e.stopPropagation();
      // Find the original data from the full dataset to get all children
      const originalGroupData = fullSystemData.find(g => g.code === group.code);
      if (originalGroupData && originalGroupData.systems.length > 0) {
        toggleExpand(groupItem, originalGroupData);
      }
    });

    treeContainer.appendChild(groupItem);

    // If we are rendering search results, automatically expand and show the children.
    if (query && hasChildren) {
        // Find the original data to ensure we can expand correctly later
        const originalGroupData = fullSystemData.find(g => g.code === group.code);
        renderFilteredChildren(groupItem, group, originalGroupData, query);
    }
  });
}

// --- NEW: Helper function to render the children of filtered results ---
function renderFilteredChildren(parentItem, filteredData, originalData, query) {
    const level = parentItem.dataset.level;

    if (level === 'group' && filteredData.systems) {
        filteredData.systems.forEach(system => {
            const sysItem = createTreeItem(system, 'system', query);
            sysItem.dataset.fullCode = filteredData.code + system.code;
            sysItem.dataset.groupCode = filteredData.code;
            sysItem.dataset.systemCode = system.code;
            const subs = system.subsystems || system.subSystems;
            const hasSub = subs && subs.length > 0;
            
            sysItem.classList.add(query && hasSub ? 'expanded' : (hasSub ? 'collapsed' : 'leaf'));

            sysItem.addEventListener('click', (e) => {
                e.stopPropagation();
                const originalSystemData = originalData.systems.find(s => s.code === system.code);
                if (hasSub) toggleExpand(sysItem, originalSystemData);
                else selectSystem(sysItem);
            });
            parentItem.parentNode.insertBefore(sysItem, parentItem.nextSibling);

            if (query && hasSub) {
                 const originalSystemData = originalData.systems.find(s => s.code === system.code);
                 renderFilteredChildren(sysItem, system, originalSystemData, query);
            }
        });
    } else if (level === 'system') {
        const subs = filteredData.subsystems || filteredData.subSystems;
        if (subs) {
            subs.forEach(sub => {
                const subItem = createTreeItem(sub, 'subsystem', query);
                subItem.dataset.fullCode = parentItem.dataset.fullCode + sub.code;
                subItem.dataset.groupCode = parentItem.dataset.groupCode;
                subItem.dataset.systemCode = parentItem.dataset.systemCode;
                subItem.dataset.subsystemCode = sub.code;
                subItem.classList.add('leaf');
                subItem.addEventListener('click', (e) => {
                    e.stopPropagation();
                    selectSystem(subItem);
                });
                parentItem.parentNode.insertBefore(subItem, parentItem.nextSibling);
            });
        }
    }
}


function toggleExpand(item, data) {
  const isExpanded = item.classList.contains('expanded');
  if (isExpanded) {
    item.classList.remove('expanded');
    item.classList.add('collapsed');
    let next = item.nextElementSibling;
    const currentLevel = item.dataset.level;
    // Determine the level of the children to remove them correctly
    const childLevelClass = currentLevel === 'group' ? 'system' : 'subsystem';
    
    while (next && (next.classList.contains(childLevelClass) || next.classList.contains('subsystem'))) {
         if (next.dataset.level <= currentLevel) break; // Stop if we hit a peer or parent
         const toRemove = next;
         next = next.nextElementSibling;
         toRemove.remove();
    }
  } else {
    item.classList.remove('collapsed');
    item.classList.add('expanded');
    renderFilteredChildren(item, data, data, ''); // Render children without a query
  }
}

function selectSystem(item) {
  document.querySelectorAll('.tree-item.selected').forEach(el => el.classList.remove('selected'));
  item.classList.add('selected');
  selectedSystemCode = item.dataset.fullCode;
  selectedSubsystemCode = item.dataset.subsystemCode || '';
  const display = document.getElementById('selectedSystemDisplay');
  const text = document.getElementById('selectedSystemText');
  text.textContent = `${selectedSystemCode} - ${item.dataset.title}`;
  display.style.display = 'block';
  updateResult();
}


// --- NEW: Main search handler function ---
function handleSystemSearch() {
    const searchInput = document.getElementById('system-search-input');
    const query = searchInput.value.trim().toLowerCase();

    // If query is empty, render the full, original tree
    if (!query) {
        buildTree(fullSystemData);
        return;
    }

    const filteredResults = [];

    fullSystemData.forEach(group => {
        // 1. Check if Group code or title matches
        const groupMatch = group.code.toLowerCase().includes(query) || group.title.toLowerCase().includes(query);
        const matchingSystems = [];

        if (group.systems) {
            group.systems.forEach(system => {
                // 2. Check if System code or title matches
                const systemMatch = system.code.toLowerCase().includes(query) || system.title.toLowerCase().includes(query);
                const matchingSubsystems = [];
                const subs = system.subsystems || system.subSystems;

                if (subs) {
                    subs.forEach(subsystem => {
                        // 3. Check if Subsystem code or title matches
                        const subsystemMatch = subsystem.code.toLowerCase().includes(query) || subsystem.title.toLowerCase().includes(query);
                        if (subsystemMatch) {
                            matchingSubsystems.push(subsystem);
                        }
                    });
                }
                
                // If system title/code matches OR any of its subsystems match...
                if (systemMatch || matchingSubsystems.length > 0) {
                    matchingSystems.push({
                        ...system,
                        // If the parent (system) matched, include all its children.
                        // Otherwise, include only the children that matched.
                        [system.subsystems ? 'subsystems' : 'subSystems']: systemMatch ? subs : matchingSubsystems
                    });
                }
            });
        }

        // If group title/code matches OR any of its systems match...
        if (groupMatch || matchingSystems.length > 0) {
            filteredResults.push({
                ...group,
                // If the parent (group) matched, include all its children.
                // Otherwise, include only the children that matched.
                systems: groupMatch ? group.systems : matchingSystems
            });
        }
    });
    
    // Render the tree with the filtered (and highlighted) results
    buildTree(filteredResults, query);
}


fetch('data/output.json')
  .then(res => res.json())
  .then(data => {
    // --- MODIFIED: Store data and set up search listener ---
    fullSystemData = data; // Store the original data
    buildTree(fullSystemData); // Initial render of the full tree

    // --- NEW: Event listener for the system search input ---
    const systemSearchInput = document.getElementById('system-search-input');
    systemSearchInput.addEventListener('input', () => {
        clearTimeout(debounceTimer);
        debounceTimer = setTimeout(handleSystemSearch, 250); // Debounce for 250ms
    });


    // --- The rest of your existing code ---
    const subSubSystemInput = document.getElementById("subSubSystemInput");
    const modelInput = document.getElementById("modelInput");
    const sdcInput = document.getElementById("sdcInput");
    const dmvInput = document.getElementById("dmvInput");
    const unitCountInput = document.getElementById("unitCountInput");
    const dmCodeResult = document.getElementById("dmCodeResult");

    function updateDcTable() {
      const unitCount = parseInt(unitCountInput.value);
      const dcTableBody = document.querySelector("#dcTable tbody");
      dcTableBody.innerHTML = "";
      if (isNaN(unitCount) || unitCount <= 0) {
        // Empty or 0: single unit 00
        const row = document.createElement("tr");

        const unitCell = document.createElement("td");
        unitCell.textContent = "00";  // Show '00' for single-unit mode

        const dcInputCell = document.createElement("td");
        const dcInput = document.createElement("input");
        dcInput.type = "text";
        dcInput.maxLength = 2;            // Only allow 2-digit DC codes
        dcInput.dataset.unit = 0;         // Track unit #0 in dataset
        dcInput.placeholder = "e.g., 12"; // Visual cue for users
        dcInput.addEventListener("input", updateResult); // Update result on typing

        dcInputCell.appendChild(dcInput);
        row.appendChild(unitCell);
        row.appendChild(dcInputCell);
        dcTableBody.appendChild(row); // Add single row for unit 00
      } else {
        // unitCount >0: build multiple rows for 01..unitCount
        for (let i = 1; i <= unitCount; i++) {
          const row = document.createElement("tr");

          const unitCell = document.createElement("td");
          unitCell.textContent = String(i).padStart(2, '0'); // 01, 02, etc.

          const dcInputCell = document.createElement("td");
          const dcInput = document.createElement("input");
          dcInput.type = "text";
          dcInput.maxLength = 2;                 // 2-digit DC codes
          dcInput.dataset.unit = i;              // Track each unit's # in dataset
          dcInput.placeholder = "e.g., 12";      // Helpful placeholder
          dcInput.addEventListener("input", updateResult); // Trigger updates

          dcInputCell.appendChild(dcInput);
          row.appendChild(unitCell);
          row.appendChild(dcInputCell);
          dcTableBody.appendChild(row);          // Add row to the table
        }
      }

    }

    function updateResult() {
      const model = modelInput.value.trim();
      const sdc = sdcInput.value.trim();
      const subsub = subSubSystemInput.value.trim();
      const subSubSystemCode = /^[0-9]$/.test(subsub) ? subsub : '0';
      const systemShort = selectedSystemCode.slice(1, 3);
      const combinedSystemCode = `${systemShort}-${selectedSubsystemCode}${subSubSystemCode}`;
      const dmvCode = dmvInput.value.trim();
      const unitCount = parseInt(unitCountInput.value) || 0;

      if (!model || !sdc || !selectedSystemCode || dmvCode.length > 1) {
        dmCodeResult.textContent = '';
        renderDownloadButtons([]);
        return;
      }

      const codes = [];
      const itemLocationCode = "D";

      if (unitCount <= 0) {
        // Only one code with unit 00
        const unitCode = "00";
        const dcInput = document.querySelector(`#dcTable input[data-unit="0"]`);
        let dcCode = dcInput ? dcInput.value.trim() : "";
        if (!dcCode || dcCode.length > 2) dcCode = "00";
        const base = `${model}-${sdc}-${combinedSystemCode}-${unitCode}-${dcCode}-${dmvCode}`;
        const full = selectedInfoCode
          ? `${base}-${selectedInfoCode}${selectedInfoVariant}-${itemLocationCode}`
          : `${base}-${itemLocationCode}`;
        codes.push(full);
      } else {
        // Multiple units starting from 01
        for (let i = 1; i <= unitCount; i++) {
          const unitCode = String(i).padStart(2, '0');
          const dcInput = document.querySelector(`#dcTable input[data-unit="${i}"]`);
          let dcCode = dcInput ? dcInput.value.trim() : "";
          if (!dcCode || dcCode.length > 2) dcCode = "00";
          const base = `${model}-${sdc}-${combinedSystemCode}-${unitCode}-${dcCode}-${dmvCode}`;
          const full = selectedInfoCode
            ? `${base}-${selectedInfoCode}${selectedInfoVariant}-${itemLocationCode}`
            : `${base}-${itemLocationCode}`;
          codes.push(full);
        }
      }

      dmCodeResult.innerHTML = codes.map(code => `<div>${code}</div>`).join('\n');
      renderDownloadButtons(codes);
    }

    window.updateResult = updateResult;

    [subSubSystemInput, modelInput, sdcInput, dmvInput, unitCountInput].forEach(el => {
      if (el) {
        el.addEventListener("change", () => {
          updateDcTable();
          updateResult();
        });
        el.addEventListener("input", () => {
          updateDcTable();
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

    updateDcTable();
    updateResult();

    fetch('info_codes.json')
      .then(res => res.json())
      .then(infoCodes => {
        const searchInput = document.getElementById("infoCodeSearch");
        const resultsTable = document.querySelector('#infoCodeResults tbody');
        const fullTable = document.getElementById("infoCodeResults");
        const selectedInfoDisplay = document.getElementById("selectedInfoCodeDisplay");

        function renderResults(data) {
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
            renderResults(results);
          });
        }
      })
      .catch(err => {
        console.error(err);
        alert("Error loading info_codes.json. Check console.");
      });
  })
  .catch(err => {
    console.error('Error loading  output.json:', err);
    alert("Error loading output_c.json. Check console and file path.");
  });