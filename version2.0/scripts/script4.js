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

function createTreeItem(data, level = 'group') {
  const item = document.createElement('div');
  item.className = `tree-item ${level}`;

  const icon = document.createElement('span');
  icon.className = 'expand-icon';

  const text = document.createElement('span');
  text.textContent = `${data.code} - ${data.title}`;

  item.appendChild(icon);
  item.appendChild(text);

  item.dataset.code = data.code;
  item.dataset.title = data.title;
  item.dataset.level = level;

  return item;
}

function buildTree(data) {
  const treeContainer = document.getElementById('systemTree');
  treeContainer.innerHTML = '';

  data.forEach(group => {
    const groupItem = createTreeItem(group, 'group');
    groupItem.dataset.fullCode = group.code;
    const hasChildren = group.systems && group.systems.length > 0;
    groupItem.classList.add(hasChildren ? 'collapsed' : 'leaf');

    groupItem.addEventListener('click', (e) => {
      e.stopPropagation();
      if (hasChildren) toggleExpand(groupItem, group);
    });

    treeContainer.appendChild(groupItem);
  });
}

function toggleExpand(item, data) {
  const isExpanded = item.classList.contains('expanded');
  if (isExpanded) {
    item.classList.remove('expanded');
    item.classList.add('collapsed');
    let next = item.nextElementSibling;
    while (next && !next.classList.contains('group')) {
      const toRemove = next;
      next = next.nextElementSibling;
      toRemove.remove();
    }
  } else {
    item.classList.remove('collapsed');
    item.classList.add('expanded');

    const level = item.dataset.level;
    if (level === 'group' && data.systems) {
      const sortedSystems = [...data.systems].sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
      sortedSystems.forEach(system => {
        const sysItem = createTreeItem(system, 'system');
        sysItem.dataset.fullCode = data.code + system.code;
        sysItem.dataset.groupCode = data.code;
        sysItem.dataset.systemCode = system.code;
        const subs = system.subsystems || system.subSystems;
        const hasSub = subs && subs.length > 0;
        sysItem.classList.add(hasSub ? 'collapsed' : 'leaf');

        sysItem.addEventListener('click', (e) => {
          e.stopPropagation();
          if (hasSub) toggleExpand(sysItem, system);
          else selectSystem(sysItem);
        });

        item.parentNode.insertBefore(sysItem, item.nextSibling);
      });
    } else if (level === 'system') {
      const subs = data.subsystems || data.subSystems;
      if (subs) {
        const sortedSubs = [...subs].sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
        sortedSubs.forEach(sub => {
          const subItem = createTreeItem(sub, 'subsystem');
          subItem.dataset.fullCode = item.dataset.fullCode + sub.code;
          subItem.dataset.groupCode = item.dataset.groupCode;
          subItem.dataset.systemCode = item.dataset.systemCode;
          subItem.dataset.subsystemCode = sub.code;
          subItem.classList.add('leaf');
          subItem.addEventListener('click', (e) => {
            e.stopPropagation();
            selectSystem(subItem);
          });
          item.parentNode.insertBefore(subItem, item.nextSibling);
        });
      }
    }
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

fetch('../data/output.json')
  .then(res => res.json())
  .then(data => {
    const subSubSystemInput = document.getElementById("subSubSystemInput");
    const modelInput = document.getElementById("modelInput");
    const sdcInput = document.getElementById("sdcInput");
    const dmvInput = document.getElementById("dmvInput");
    const unitCountInput = document.getElementById("unitCountInput");
    const dmCodeResult = document.getElementById("dmCodeResult");

    buildTree(data);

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

    fetch('../data/info_codes.json')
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
