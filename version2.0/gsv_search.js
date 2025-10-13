document.addEventListener('DOMContentLoaded', () => {
    // MODIFIED: Target elements inside the new GSV modal
    const searchInput = document.getElementById('gsv-search-input');
    const resultsContainer = document.getElementById('gsv-results-container');
    let allSystemsData = []; // To store the fetched data
    let debounceTimer;

    /**
     * Fetches the JSON data from the file.
     */
    async function loadData() {
        try {
            // Make sure this path is correct for your project structure
            const response = await fetch('general_air_vehicles.json'); 
            if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
            allSystemsData = await response.json();
            // Only search when the modal is opened and data is loaded.
        } catch (error) {
            console.error("Error loading JSON data:", error);
            resultsContainer.innerHTML = `<div class="error-message"><strong>Error:</strong> Could not load data from <code>gsv.json</code>. Please check the file exists and is valid.</div>`;
        }
    }

    /**
     * Renders the search results on the page.
     * @param {Array} results - The filtered array of systems to display.
     * @param {string} query - The search query string for highlighting.
     */
    function renderResults(results, query) {
        resultsContainer.innerHTML = '';

        if (results.length === 0) {
            resultsContainer.innerHTML = `<div class="info-message">No results found for "${query}"</div>`;
            return;
        }
        
        const queryRegex = new RegExp(query.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&'), 'gi');

        function highlight(text) {
            if (!query || !text) return text;
            return text.replace(queryRegex, match => `<span class="highlight">${match}</span>`);
        }

        results.forEach(system => {
            const systemBlock = document.createElement('div');
            systemBlock.className = 'gsv-result-block';
            
            const systemHeader = document.createElement('h1');
            systemHeader.innerHTML = highlight(`${system.system_letter} - ${system.system_title}`);
            systemBlock.appendChild(systemHeader);

            system.subsystems.forEach(subsystem => {
                const subsystemHeader = document.createElement('h2');
                subsystemHeader.innerHTML = highlight(`${subsystem.system_code} - ${subsystem.title}`);
                systemBlock.appendChild(subsystemHeader);

                const list = document.createElement('ul');
                subsystem.sub_subsystems.forEach(detail => {
                    const listItem = document.createElement('li');
                    const titleHTML = highlight(`${detail.subsystem_code} - ${detail.title}`);
                    const definitionText = detail.definition || detail.description || 'No definition provided.';
                    const definitionHTML = highlight(definitionText);

                    listItem.innerHTML = `<strong>${titleHTML}</strong>: ${definitionHTML}`;
                    list.appendChild(listItem);
                });
                systemBlock.appendChild(list);
            });

            resultsContainer.appendChild(systemBlock);
        });
    }
    
    /**
     * Performs the search on the loaded data, filtering the hierarchy.
     */
    function handleSearch() {
        const query = searchInput.value.trim().toLowerCase();

        if (query.length < 2) {
            resultsContainer.innerHTML = `<div class="info-message">Start typing above to search the systems.</div>`;
            return;
        }

        const filteredResults = [];

        allSystemsData.forEach(system => {
            const systemTitleMatch = system.system_title.toLowerCase().includes(query);
            const matchingSubsystems = [];

            system.subsystems.forEach(subsystem => {
                const subsystemTitleMatch = subsystem.title.toLowerCase().includes(query);
                const matchingDetails = [];

                if (subsystem.sub_subsystems) {
                    subsystem.sub_subsystems.forEach(detail => {
                        const titleMatch = detail.title.toLowerCase().includes(query);
                        const definitionMatch = (detail.definition || "").toLowerCase().includes(query);
                        const descriptionMatch = (detail.description || "").toLowerCase().includes(query);

                        if (titleMatch || definitionMatch || descriptionMatch) {
                            matchingDetails.push(detail);
                        }
                    });
                }

                if (subsystemTitleMatch || matchingDetails.length > 0) {
                    matchingSubsystems.push({
                        ...subsystem,
                        sub_subsystems: subsystemTitleMatch ? subsystem.sub_subsystems : matchingDetails
                    });
                }
            });

            if (systemTitleMatch || matchingSubsystems.length > 0) {
                filteredResults.push({
                    ...system,
                    subsystems: systemTitleMatch ? system.subsystems : matchingSubsystems
                });
            }
        });

        renderResults(filteredResults, searchInput.value);
    }

    searchInput.addEventListener('input', () => {
        clearTimeout(debounceTimer);
        debounceTimer = setTimeout(handleSearch, 250); 
    });

    // Load data when the script runs, but only render when the user interacts
    loadData();
});