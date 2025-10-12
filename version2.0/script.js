document.addEventListener('DOMContentLoaded', () => {
    const searchInput = document.getElementById('search-input');
    const resultsContainer = document.getElementById('results-container');
    let allSystemsData = []; // To store the fetched data
    let debounceTimer;

    /**
     * Fetches the JSON data from the file.
     */
    async function loadData() {
        try {
            const response = await fetch('gsv.json');
            if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
            allSystemsData = await response.json();
            resultsContainer.innerHTML = `<div class="info-message">Start typing above to search the systems.</div>`;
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
        // Clear previous results
        resultsContainer.innerHTML = '';

        if (results.length === 0) {
            resultsContainer.innerHTML = `<div class="info-message">No results found for "${query}"</div>`;
            return;
        }
        
        // Create a RegExp for the query to perform case-insensitive and global highlighting
        const queryRegex = new RegExp(query.replace(/[-/\\^$*+?.()|[\]{}]/g, '\\$&'), 'gi');

        function highlight(text) {
            if (!query || !text) return text;
            return text.replace(queryRegex, match => `<span class="highlight">${match}</span>`);
        }

        results.forEach(system => {
            const systemBlock = document.createElement('div');
            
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

                    listItem.innerHTML = `<strong>${titleHTML}</strong>${definitionHTML}`;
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
            // 1. Check if System Title matches
            const systemTitleMatch = system.system_title.toLowerCase().includes(query);
            const matchingSubsystems = [];

            system.subsystems.forEach(subsystem => {
                // 2. Check if Subsystem Title matches
                const subsystemTitleMatch = subsystem.title.toLowerCase().includes(query);
                const matchingDetails = [];

                if (subsystem.sub_subsystems) {
                    subsystem.sub_subsystems.forEach(detail => {
                        // 3. Check if Sub-Subsystem Title or Definition/Description matches
                        const titleMatch = detail.title.toLowerCase().includes(query);
                        const definitionMatch = (detail.definition || "").toLowerCase().includes(query);
                        const descriptionMatch = (detail.description || "").toLowerCase().includes(query);

                        if (titleMatch || definitionMatch || descriptionMatch) {
                            matchingDetails.push(detail);
                        }
                    });
                }

                // If subsystem title matches OR any details within it match
                if (subsystemTitleMatch || matchingDetails.length > 0) {
                    matchingSubsystems.push({
                        ...subsystem,
                        // Only include the matching details, OR all details if the subsystem title matched.
                        sub_subsystems: matchingDetails.length > 0 ? matchingDetails : (subsystemTitleMatch ? subsystem.sub_subsystems : [])
                    });
                }
            });

            // If system title matches OR any subsystems within it match
            if (systemTitleMatch || matchingSubsystems.length > 0) {
                filteredResults.push({
                    ...system,
                    // Only include the matching subsystems, OR all subsystems if the system title matched.
                    subsystems: matchingSubsystems.length > 0 ? matchingSubsystems : (systemTitleMatch ? system.subsystems : [])
                });
            }
        });

        renderResults(filteredResults, searchInput.value);
    }

    // --- Event Listener with Debouncing ---
    // Debouncing improves performance by delaying the search until the user pauses typing.
    searchInput.addEventListener('input', () => {
        clearTimeout(debounceTimer);
        debounceTimer = setTimeout(() => {
            handleSearch();
        }, 250); // Wait for 250ms after the user stops typing
    });

    // Initial load of the data
    loadData();
});