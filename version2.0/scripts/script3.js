let selectedInfoCode = '';
let selectedInfoVariant = ''; // Track selected info code

function setDefaultOption(select, text = "Select...") {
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
        if (dmCodes.length > 1) {
            allBtn.disabled = false;
            allBtn.onclick = () => {
                dmCodes.forEach(code => {
                    generateDMDoc([code], `${code}.docx`);
                });
            };
        } else {
            allBtn.disabled = true;
        }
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

// ===========================================================
// DMCode Hierarchy
// ===========================================================
fetch('../data/output.json')
    .then(response => response.json())
    .then(data => {
        const mainDropdown = document.getElementById("mainDropdown");
        const systemDropdown = document.getElementById("systemDropdown");
        const subSystemDropdown = document.getElementById("subSystemDropdown");
        const subSubSystemInput = document.getElementById("subSubSystemInput");
        const modelInput = document.getElementById("modelInput");
        const sdcInput = document.getElementById("sdcInput")
        const dmvInput = document.getElementById("dmvInput");
        const unitCountInput = document.getElementById("unitCountInput");
        const dmCodeResult = document.getElementById("dmCodeResult");
        

        setDefaultOption(mainDropdown, "Select Main");
        data.forEach(main => {
            const option = document.createElement("option");
            option.value = main.code;
            option.textContent = main.title;
            mainDropdown.appendChild(option);
        });

        mainDropdown.addEventListener("change", () => {
            const selectedMain = data.find(d => d.code === mainDropdown.value);
            systemDropdown.innerHTML = "";
            subSystemDropdown.innerHTML = "";

            if (selectedMain) {
                setDefaultOption(systemDropdown, "Select System");
                selectedMain.systems.forEach(sys => {
                    const option = document.createElement("option");
                    option.value = sys.code;
                    option.textContent = `${sys.code} - ${sys.title}`;

                    systemDropdown.appendChild(option);
                });
            }
            systemDropdown.dispatchEvent(new Event("change"));
        });

        systemDropdown.addEventListener("change", () => {
            const selectedMain = data.find(d => d.code === mainDropdown.value);
            if (!selectedMain) return;

            const selectedSystem = selectedMain.systems.find(s => s.code === systemDropdown.value);
            subSystemDropdown.innerHTML = "";

            if (selectedSystem) {
                setDefaultOption(subSystemDropdown, "Select SubSystem");
                selectedSystem.subSystems.forEach(sub => {
                    const option = document.createElement("option");
                    option.value = sub.code;
                    option.textContent = `${sub.code}-${sub.title}`;
                    subSystemDropdown.appendChild(option);
                });
            }
            subSystemDropdown.dispatchEvent(new Event("change"));
        });

        function updateDcTable() {
            const unitCount = parseInt(unitCountInput.value) || 1;
            const dcTableBody = document.querySelector("#dcTable tbody");
            dcTableBody.innerHTML = "";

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

        function updateResult() {
            const model = modelInput.value.trim();
            const sdc = sdcInput.value.trim();
            const mainCode = mainDropdown.value || '';
            const systemCode = systemDropdown.value || '';
            const subSystemCode = subSystemDropdown.value || '';
            const dmvCode = dmvInput.value.trim();
            const unitCount = parseInt(unitCountInput.value) || 1;

            if (!model || !sdc|| !mainCode || !systemCode || dmvCode.length > 1) {
                dmCodeResult.textContent = '';
                renderDownloadButtons([]);
                return;
            }

            const codes = [];
            for (let i = 1; i <= unitCount; i++) {
                const unitCode = String(i).padStart(2, '0');

                const dcInput = document.querySelector(`#dcTable input[data-unit="${i}"]`);
                let dcCode = dcInput ? dcInput.value.trim() : "";
                if (!dcCode || dcCode.length > 2) dcCode = "00";

                // Get subsubsystem value (default = 0 if empty or invalid)
                let subSubSystemCode = subSubSystemInput?.value.trim() || "0";
                if (!/^[0-9]$/.test(subSubSystemCode)) subSubSystemCode = "0";

                // Combine subSystemCode (assumed to be 1 digit) + subSubSystemCode (1 digit) = 2-digit code
                const combinedSubSystemCode = subSystemCode + subSubSystemCode;

                const itemLocationCode = "D"; // set item location here
                const base = `${model}-${sdc}-${systemCode}-${combinedSubSystemCode}-${unitCode}-${dcCode}-${dmvCode}`;
                const full = selectedInfoCode
                    ? `${base}-${selectedInfoCode}${selectedInfoVariant}-${itemLocationCode}`
                    : `${base}-${itemLocationCode}`;
                codes.push(full);
            }


            dmCodeResult.innerHTML = codes.map(code => `<div>${code}</div>`).join('\n');
            renderDownloadButtons(codes);
        }

        [mainDropdown, systemDropdown, subSystemDropdown,
            modelInput,sdcInput, dmvInput, unitCountInput]
            .forEach(el => {
                el.addEventListener("change", () => {
                    updateDcTable();
                    updateResult();
                });
                el.addEventListener("input", () => {
                    updateDcTable();
                    updateResult();
                });
            });

        mainDropdown.dispatchEvent(new Event("change"));

        const variantInput = document.getElementById("infoCodeVariantInput");
        if (variantInput) {
            variantInput.addEventListener("input", () => {
                selectedInfoVariant = variantInput.value.trim();
                updateResult();
            });
        }
        updateDcTable();
        updateResult();

        // ===========================================================
        // INFO CODES SEARCH
        // ===========================================================
        fetch('../data/info_codes.json')
            .then(response => {
                if (!response.ok) {
                    throw new Error(`Error loading info_codes.json: ${response.status}`);
                }
                return response.json();
            })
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
                            updateResult();
                        });

                        resultsTable.appendChild(row);
                    });
                }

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
            })
            .catch(error => {
                console.error(error);
                alert("Error loading info_codes.json. Check console.");
            });
    });
