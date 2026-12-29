/*
// Microsoft Graph API Configuration
const GRAPH_CONFIG = {
    CLIENT_ID: 'YOUR_CLIENT_ID', // Replace with your Azure app Client ID
    AUTHORITY: 'https://login.microsoftonline.com/common',
    REDIRECT_URI: 'http://localhost:8000', // Update if deployed elsewhere
    SCOPES: ['Mail.Send', 'User.Read'],
    EMAIL_RECIPIENTS: [
        'musictechnical@barbican.org.uk',
        'concerthallperformancereport@barbican.org.uk'
    ]
};

let msalInstance = null;
let accessToken = null;

// Initialize MSAL (Microsoft Authentication Library)
async function initializeMSAL() {
    if (msalInstance) return msalInstance;

    msalInstance = new msal.PublicClientApplication({
        auth: {
            clientId: GRAPH_CONFIG.CLIENT_ID,
            authority: GRAPH_CONFIG.AUTHORITY,
            redirectUri: GRAPH_CONFIG.REDIRECT_URI
        },
        cache: {
            cacheLocation: 'sessionStorage'
        }
    });

    await msalInstance.initialize();
    return msalInstance;
}

// Authenticate with Microsoft
async function authenticateWithMicrosoft() {
    try {
        const msalApp = await initializeMSAL();
        const accounts = msalApp.getAllAccounts();

        if (accounts.length > 0) {
            // User already logged in
            const response = await msalApp.acquireTokenSilent({
                scopes: GRAPH_CONFIG.SCOPES,
                account: accounts[0]
            });
            accessToken = response.accessToken;
            return true;
        } else {
            // Need to log in
            const response = await msalApp.loginPopup({
                scopes: GRAPH_CONFIG.SCOPES
            });
            accessToken = response.accessToken;
            return true;
        }
    } catch (error) {
        console.error('Authentication error:', error);
        // Fallback to interactive login
        try {
            const msalApp = await initializeMSAL();
            const response = await msalApp.loginPopup({
                scopes: GRAPH_CONFIG.SCOPES
            });
            accessToken = response.accessToken;
            return true;
        } catch (err) {
            console.error('Login failed:', err);
            return false;
        }
    }
}

// Send email via Microsoft Graph
async function sendEmailViaGraph(pdfDoc, showName, subject, body) {
    if (!accessToken) {
        alert('Not authenticated. Please log in first.');
        return false;
    }

    try {
        // Get PDF as blob and convert to base64
        const pdfBlob = pdfDoc.output('blob');
        const reader = new FileReader();
        const base64Promise = new Promise((resolve, reject) => {
            reader.onload = () => resolve(reader.result.split(',')[1]);
            reader.onerror = reject;
            reader.readAsDataURL(pdfBlob);
        });
        const base64PDF = await base64Promise;

        const emailMessage = {
            message: {
                subject: subject,
                body: {
                    contentType: 'HTML',
                    content: body
                },
                toRecipients: GRAPH_CONFIG.EMAIL_RECIPIENTS.map(email => ({
                    emailAddress: { address: email }
                }))
            },
            saveToSentItems: true
        };

        // Add attachment if supported
        if (base64PDF) {
            emailMessage.message.attachments = [
                {
                    '@odata.type': '#microsoft.graph.fileAttachment',
                    name: `${showName.toLowerCase().split(' ').join('_')}_show_report.pdf`,
                    contentBytes: base64PDF
                }
            ];
        }

        const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${accessToken}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(emailMessage)
        });

        if (response.ok) {
            console.log('Email sent successfully');
            return true;
        } else {
            const error = await response.json();
            console.error('Failed to send email:', error);
            alert(`Failed to send email: ${error.error.message}`);
            return false;
        }
    } catch (error) {
        console.error('Error sending email:', error);
        alert(`Error sending email: ${error.message}`);
        return false;
    }
}
*/

// Ensure the DOM is fully loaded before running the script
document.addEventListener('DOMContentLoaded', function() {
    const STORAGE_KEY = 'barbican-show-report';
    let selectedTechnicians = [];
    let selectedPA = '';

    // Save form data to localStorage
    function saveFormData() {
        const formData = {
            showDate: document.getElementById('show-date').value,
            showNumber: document.getElementById('show-number').value,
            showName: document.getElementById('show-name').value,
            venue: document.getElementById('venue').value,
            otherVenue: document.getElementById('other-venue').value,
            roofSetting: document.getElementById('roof-setting').value,
            luxReading: document.getElementById('lux-reading').checked,
            comments: document.getElementById('comments').value,
            technicians: selectedTechnicians,
            freelancers: document.getElementById('Freelancers').value,
            washupMeeting: document.getElementById('washup-meeting').checked,
            pa: selectedPA,
            // Save equipment checkboxes
            equipment: {},
            // Save times table
            times: [],
            // Save lux readings
            luxReadings: []
        };

        // Save equipment checkbox states and quantities
        document.querySelectorAll('#equipmentAccordion input[type="checkbox"]').forEach(checkbox => {
            const row = checkbox.closest('div.d-flex');
            const numberInput = row.querySelector('input[type="number"]');
            formData.equipment[checkbox.value] = {
                checked: checkbox.checked,
                quantity: numberInput ? numberInput.value : null
            };
        });

        // Save times table rows
        document.querySelectorAll('#times-table-body tr').forEach(row => {
            const inputs = row.querySelectorAll('input[type="time"]');
            formData.times.push({
                startTime: inputs[0].value,
                endTime: inputs[1].value
            });
        });

        // Save lux readings if applicable
        if (formData.luxReading) {
            document.querySelectorAll('#lux-readings-table tbody tr').forEach(row => {
                const inputs = row.querySelectorAll('input[type="number"]');
                formData.luxReadings.push({
                    stageLeft: inputs[0].value,
                    stageRight: inputs[1].value
                });
            });
        }

        localStorage.setItem(STORAGE_KEY, JSON.stringify(formData));
        console.log('Form data saved to localStorage', formData);
    }

    // Load form data from localStorage
    function loadFormData() {
        const saved = localStorage.getItem(STORAGE_KEY);
        if (saved) {
            const formData = JSON.parse(saved);
            selectedPA = formData.pa || '';
            document.getElementById('show-date').value = formData.showDate || '';
            document.getElementById('show-number').value = formData.showNumber || '';
            document.getElementById('show-name').value = formData.showName || '';
            document.getElementById('venue').value = formData.venue || 'Concert Hall';
            document.getElementById('other-venue').value = formData.otherVenue || '';
            document.getElementById('roof-setting').value = formData.roofSetting || '';
            document.getElementById('lux-reading').checked = formData.luxReading || false;
            // Dispatch change event to show/hide lux table AND checkbox container
            if (formData.luxReading) {
                document.getElementById('lux-reading-checkbox-container').style.display = 'block';
                document.getElementById('lux-reading-container').style.display = 'block';
            }
            document.getElementById('lux-reading').dispatchEvent(new Event('change'));
            document.getElementById('comments').value = formData.comments || '';
            selectedTechnicians = Array.isArray(formData.technicians)
                ? formData.technicians
                : formData.technicians ? [formData.technicians] : [];
            document.getElementById('Freelancers').value = formData.freelancers || '';
            document.getElementById('washup-meeting').checked = formData.washupMeeting || false;

            // Restore equipment checkbox states and quantities
            if (formData.equipment) {
                setTimeout(() => {
                    document.querySelectorAll('#equipmentAccordion input[type="checkbox"]').forEach(checkbox => {
                        const row = checkbox.closest('div.d-flex');
                        const numberInput = row.querySelector('input[type="number"]');
                        if (formData.equipment[checkbox.value]) {
                            checkbox.checked = formData.equipment[checkbox.value].checked;
                            if (numberInput && formData.equipment[checkbox.value].quantity) {
                                numberInput.value = formData.equipment[checkbox.value].quantity;
                            }
                            checkbox.dispatchEvent(new Event('change'));
                        }
                    });
                }, 100);
            }

            // Restore times table rows
            if (formData.times && formData.times.length > 0) {
                setTimeout(() => {
                    // Clear existing rows except first
                    const timesTableBody = document.getElementById('times-table-body');
                    while (timesTableBody.rows.length > 1) {
                        timesTableBody.removeChild(timesTableBody.lastElementChild);
                    }
                    
                    // Add rows
                    formData.times.forEach((time, index) => {
                        if (index === 0) {
                            // Update first row
                            const firstRow = timesTableBody.rows[0];
                            const inputs = firstRow.querySelectorAll('input[type="time"]');
                            inputs[0].value = time.startTime;
                            inputs[1].value = time.endTime;
                        } else {
                            // Add new rows
                            const newRow = document.createElement('tr');
                            newRow.innerHTML = `
                                <td><input type="time" class="form-control form-control-sm" value="${time.startTime}"></td>
                                <td><input type="time" class="form-control form-control-sm" value="${time.endTime}"></td>
                            `;
                            timesTableBody.appendChild(newRow);
                        }
                    });
                }, 150);
            }

            // Restore lux readings
            if (formData.luxReadings && formData.luxReadings.length > 0) {
                setTimeout(() => {
                    const rows = document.querySelectorAll('#lux-readings-table tbody tr');
                    formData.luxReadings.forEach((reading, index) => {
                        const inputs = rows[index].querySelectorAll('input[type="number"]');
                        if (inputs[0]) inputs[0].value = reading.stageLeft;
                        if (inputs[1]) inputs[1].value = reading.stageRight;
                    });
                    console.log('Lux readings restored from localStorage');
                }, 300);
            }

            console.log('Form data loaded from localStorage', formData);
        }
    }

    // Set up auto-save on input changes
    const form = document.querySelector('form');
    form.addEventListener('input', saveFormData);
    form.addEventListener('change', saveFormData);

    // Load saved data on page load
    loadFormData();
    
    // Clear form data from localStorage
    function clearFormData() {
        localStorage.removeItem(STORAGE_KEY);
        console.log('Form data cleared from localStorage');
    }
    
    // Set today's date
    document.getElementById('show-date').valueAsDate = new Date();

    // Populate venue options
    const venueSelect = document.getElementById('venue');
    const venues = [
        'Concert Hall', 
        'Auditorium 1', 
        'Auditorium 2', 
        'Cinema 1', 
        'Frobisher 1,2,3', 
        'Frobisher 4,5,6', 
        'Club Stage', 
        'Free Stage', 
        'Garden Room', 
        'Conservatory', 
        'Conservatory Terrace',
        'Other'
    ];

    venues.forEach(venue => {
        const option = document.createElement('option');
        option.value = venue;
        option.textContent = venue;
        venueSelect.appendChild(option);
    });

    // Show/hide "Other venue" input based on selection
    venueSelect.addEventListener('change', function() {
        const otherVenueContainer = document.getElementById('other-venue-container');
        if (this.value === 'Other') {
            otherVenueContainer.style.display = 'block';
        } else {
            otherVenueContainer.style.display = 'none';
        }
    });

    // Show/hide "Roof Setting" based on venue selection
    venueSelect.addEventListener('change', function() {
        const roofSettingContainer = document.getElementById('roof-setting-container');
        if (this.value === 'Concert Hall') {
            roofSettingContainer.style.display = 'block';
        } else {
            roofSettingContainer.style.display = 'none';
        }
    });
    
    // Show/hide "Lux Reading" based on venue selection
    venueSelect.addEventListener('change', function() {
        const luxReadingCheckboxContainer = document.getElementById('lux-reading-checkbox-container');
        if (this.value === 'Concert Hall') {
            luxReadingCheckboxContainer.style.display = 'block';
        } else {
            luxReadingCheckboxContainer.style.display = 'none';
        }
    });

    // Show Lux Reading container when Lux Reading checkbox is checked
    const luxReadingCheckbox = document.getElementById('lux-reading');
    luxReadingCheckbox.addEventListener('change', function() {
        const luxReadingContainer = document.getElementById('lux-reading-container');
        if (this.checked) {
            luxReadingContainer.style.display = 'block';
        } else {
            luxReadingContainer.style.display = 'none';
        }
    });

    // Show/hide "Other roof" input based on selection
    const roofSelect = document.getElementById('roof-setting');
    roofSelect.addEventListener('change', function() {
        const otherRoofContainer = document.getElementById('other-roof-container');
        if (this.value === 'other') {
            otherRoofContainer.style.display = 'block';
        } else {
            otherRoofContainer.style.display = 'none';
        }
    });

    // Populate "Equipment" options based on Venue selection
    const equipmentData = {};

    //Fetch equipment data from JSON file
    fetch('equipment.json')
        .then(response => response.json())
        .then(data => {
            Object.assign(equipmentData, data);
            // Set Concert Hall as default and trigger population AFTER data loads
            venueSelect.value = 'Concert Hall';
            venueSelect.dispatchEvent(new Event('change'));
        })
        .catch(error => console.error('Error fetching equipment data:', error));

    // Listen for venue change
    venueSelect.addEventListener('change', function() {
        const selectedVenue = this.value;

        if (selectedVenue !== 'Concert Hall') {
            selectedPA = '';
        }

        if (selectedVenue === 'Other') {
            //Clear equipment and add one default row + Other button
            const avContainer = document.querySelector('#avCollapse .accordion-body');
            const lightingContainer = document.querySelector('#lightingCollapse .accordion-body');
            const soundContainer = document.querySelector('#soundCollapse .accordion-body');

            avContainer.innerHTML = '';
            addOtherEquipmentRow(avContainer, 'av');
            const avOtherBtn = document.createElement('button');
            avOtherBtn.type = 'button';
            avOtherBtn.className = 'btn btn-sm btn-secondary';
            avOtherBtn.textContent = 'Other';
            avOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(avContainer, 'av');
            });
            avContainer.appendChild(avOtherBtn);

            lightingContainer.innerHTML = '';
            addOtherEquipmentRow(lightingContainer, 'lighting');
            const lightingOtherBtn = document.createElement('button');
            lightingOtherBtn.type = 'button';
            lightingOtherBtn.className = 'btn btn-sm btn-secondary';
            lightingOtherBtn.textContent = 'Other';
            lightingOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(lightingContainer, 'lighting');
            });
            lightingContainer.appendChild(lightingOtherBtn);

            soundContainer.innerHTML = '';
            addOtherEquipmentRow(soundContainer, 'sound');
            const soundOtherBtn = document.createElement('button');
            soundOtherBtn.type = 'button';
            soundOtherBtn.className = 'btn btn-sm btn-secondary';
            soundOtherBtn.textContent = 'Other';
            soundOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(soundContainer, 'sound');
            });
            soundContainer.appendChild(soundOtherBtn);
        } else {
            const soundKit = equipmentData[selectedVenue].sound;
            const avKit = equipmentData[selectedVenue].av;
            const lightingKit = equipmentData[selectedVenue].lighting;

            // Populate equipment sections
            const avContainer = document.querySelector('#avCollapse .accordion-body');
            const lightingContainer = document.querySelector('#lightingCollapse .accordion-body');
            const soundContainer = document.querySelector('#soundCollapse .accordion-body');

            avContainer.innerHTML = '';
            lightingContainer.innerHTML = '';
            soundContainer.innerHTML = '';

            avKit.forEach(item => {
                const checkDiv = document.createElement('div');
                checkDiv.className = 'd-flex align-items-center justify-content-between mb-2';
                
                let html = `<div class="pb-2">
                                <input class="form-check-input" type="checkbox" value="${item.name}" id="av-${item.name}">
                                <label class="form-check-label" for="av-${item.name}">${item.name}</label>
                            </div>`;
                
                if (item.type === 'number') {
                    html += `<div class="input-group" style="width: 100px; height: 32px; display: none;">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.nextElementSibling.stepDown(); this.nextElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">−</button>
                                <input class="form-control text-center" type="number" value="1" min="1" max="${item.max}" style="padding: 2px; height: 100%">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.previousElementSibling.stepUp(); this.previousElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">+</button>
                            </div>`;
                }
                
                checkDiv.innerHTML = html;

                if (item.type === 'number') {
                    const checkBox = checkDiv.querySelector('input[type="checkbox"]');
                    const inputGroup = checkDiv.querySelector('.input-group');
                    checkBox.addEventListener('change', () => {
                        inputGroup.style.display = checkBox.checked ? 'flex' : 'none';
                    });
                }

                avContainer.appendChild(checkDiv);
            });

            // Add "Other" button for AV
            const avOtherBtn = document.createElement('button');
            avOtherBtn.type = 'button';
            avOtherBtn.className = 'btn btn-sm btn-secondary';
            avOtherBtn.textContent = 'Other';
            avOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(avContainer, 'av');
            });
            avContainer.appendChild(avOtherBtn);

            lightingKit.forEach(item => {
                const checkDiv = document.createElement('div');
                checkDiv.className = 'd-flex align-items-center justify-content-between mb-2';
                
                let html = `<div class="pb-2">
                                <input class="form-check-input" type="checkbox" value="${item.name}" id="lighting-${item.name}">
                                <label class="form-check-label" for="lighting-${item.name}">${item.name}</label>
                            </div>`;
                
                if (item.type === 'number') {
                    html += `<div class="input-group" style="width: 100px; height: 32px; display: none;">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.nextElementSibling.stepDown(); this.nextElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">−</button>
                                <input class="form-control text-center" type="number" value="1" min="1" max="${item.max}" style="padding: 2px; height: 100%">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.previousElementSibling.stepUp(); this.previousElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">+</button>
                            </div>`;
                }
                
                checkDiv.innerHTML = html;

                if (item.type === 'number') {
                    const checkBox = checkDiv.querySelector('input[type="checkbox"]');
                    const inputGroup = checkDiv.querySelector('.input-group');
                    checkBox.addEventListener('change', () => {
                        inputGroup.style.display = checkBox.checked ? 'flex' : 'none';
                    });
                }

                lightingContainer.appendChild(checkDiv);
            });

            // Add "Other" button for Lighting
            const lightingOtherBtn = document.createElement('button');
            lightingOtherBtn.type = 'button';
            lightingOtherBtn.className = 'btn btn-sm btn-secondary';
            lightingOtherBtn.textContent = 'Other';
            lightingOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(lightingContainer, 'lighting');
            });
            lightingContainer.appendChild(lightingOtherBtn);

            soundKit.forEach(item => {
                if (item.type === 'select') {
                    const selectDiv = document.createElement('div');
                    selectDiv.className = 'mb-2';
                    const label = document.createElement('label');
                    label.className = 'form-label';
                    label.htmlFor = 'sound-pa';
                    label.textContent = item.name;
                    const select = document.createElement('select');
                    select.className = 'form-select';
                    select.id = 'sound-pa';
                    const defaultOption = document.createElement('option');
                    defaultOption.value = '';
                    defaultOption.textContent = 'N/A';
                    select.appendChild(defaultOption);
                    item.options.forEach(name => {
                        const option = document.createElement('option');
                        option.value = name;
                        option.textContent = name;
                        select.appendChild(option);
                    });
                    select.value = selectedPA;
                    select.addEventListener('change', () => {
                        selectedPA = select.value;
                    });
                    selectDiv.append(label, select);
                    soundContainer.appendChild(selectDiv);
                    return;
                }

                const checkDiv = document.createElement('div');
                checkDiv.className = 'd-flex align-items-center justify-content-between mb-2';
                
                let html = `<div class="pb-2">
                                <input class="form-check-input" type="checkbox" value="${item.name}" id="sound-${item.name}">
                                <label class="form-check-label" for="sound-${item.name}">${item.name}</label>
                            </div>`;
                
                if (item.type === 'number') {
                    html += `<div class="input-group" style="width: 100px; height: 32px; display: none;">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.nextElementSibling.stepDown(); this.nextElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">−</button>
                                <input class="form-control text-center" type="number" value="1" min="1" max="${item.max}" style="padding: 2px; height: 100%">
                                <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.previousElementSibling.stepUp(); this.previousElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 4px 8px;">+</button>
                            </div>`;
                }
                
                checkDiv.innerHTML = html;

                if (item.type === 'number') {
                    const checkBox = checkDiv.querySelector('input[type="checkbox"]');
                    const inputGroup = checkDiv.querySelector('.input-group');
                    checkBox.addEventListener('change', () => {
                        inputGroup.style.display = checkBox.checked ? 'flex' : 'none';
                    });
                }

                soundContainer.appendChild(checkDiv);
            });

            // Add "Other" button for Sound
            const soundOtherBtn = document.createElement('button');
            soundOtherBtn.type = 'button';
            soundOtherBtn.className = 'btn btn-sm btn-secondary';
            soundOtherBtn.textContent = 'Other';
            soundOtherBtn.addEventListener('click', function() {
                addOtherEquipmentRow(soundContainer, 'sound');
            });
            soundContainer.appendChild(soundOtherBtn);
        }
    });

    // Helper function to add custom equipment row
    function addOtherEquipmentRow(container, category) {
        const rowDiv = document.createElement('div');
        rowDiv.className = 'd-flex align-items-center mb-2 gap-2';
        
        const deleteRowBtn = document.createElement('button');
        deleteRowBtn.type = 'button';
        deleteRowBtn.className = 'btn btn-sm border-dark';
        deleteRowBtn.textContent = '✕';
        deleteRowBtn.style.padding = '2px 6px';
        deleteRowBtn.style.lineHeight = '1';
        deleteRowBtn.style.flexShrink = '0';
        deleteRowBtn.addEventListener('click', function(e) {
            e.preventDefault();
            container.removeChild(rowDiv);
        });
        rowDiv.appendChild(deleteRowBtn);

        const textInput = document.createElement('input');
        textInput.type = 'text';
        textInput.className = 'form-control form-control-sm';
        textInput.placeholder = 'Equipment name';
        textInput.style.flex = '1 1 auto';
        textInput.style.minWidth = '0';
        
        const numberInputGroup = document.createElement('div');
        numberInputGroup.className = 'input-group input-group-sm';
        numberInputGroup.style.width = '70px';
        numberInputGroup.style.height = '32px';
        numberInputGroup.style.flexShrink = '0';
        
        numberInputGroup.innerHTML = `
            <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.nextElementSibling.stepDown(); this.nextElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 2px 4px;">−</button>
            <input class="form-control text-center" type="number" value="1" min="1" max="99" style="padding: 2px; height: 100%">
            <button class="btn btn-sm btn-outline-secondary" type="button" onclick="this.previousElementSibling.stepUp(); this.previousElementSibling.dispatchEvent(new Event('change', { bubbles: true }));" style="padding: 2px 4px;">+</button>
        `;
        
        rowDiv.appendChild(textInput);
        rowDiv.appendChild(numberInputGroup);
        
        // Insert before the "Other" button (which is the last child)
        container.insertBefore(rowDiv, container.lastElementChild);
    }

    // Handle time table add/remove rows
    const addTimeRowBtn = document.getElementById('add-time-row');
    const removeTimeRowBtn = document.getElementById('remove-time-row');
    const timesTableBody = document.getElementById('times-table-body');

    addTimeRowBtn.addEventListener('click', function() {
        const newRow = document.createElement('tr');
        newRow.innerHTML = `
            <td><input type="time" class="form-control form-control-sm"></td>
            <td><input type="time" class="form-control form-control-sm"></td>
        `;
        timesTableBody.appendChild(newRow);
    });

    removeTimeRowBtn.addEventListener('click', function() {
        if (timesTableBody.rows.length > 1) {
            timesTableBody.removeChild(timesTableBody.lastElementChild);
        }
    });

    // Load technician select
    const technicianList = {};

    fetch('technicians.json')
    .then(response => {
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
        return response.json();
    })
    .then(data => {
        const container = document.querySelector('#techniciansCollapse .accordion-body');

        Object.values(data).forEach((name, index) => {
            const row = document.createElement('div');
            row.className = 'pb-2';

            const checkbox = document.createElement('input');
            checkbox.type = 'checkbox';
            checkbox.className = 'form-check-input';
            checkbox.id = `technician-${index}`;
            checkbox.value = name;
            checkbox.checked = selectedTechnicians.includes(name);

            checkbox.addEventListener('change', () => {
                selectedTechnicians = Array.from(
                    container.querySelectorAll('input:checked'),
                    input => input.value
                );
            });

            const label = document.createElement('label');
            label.className = 'form-check-label';
            label.htmlFor = checkbox.id;
            label.textContent = name;

            row.append(checkbox, ' ', label);
            container.appendChild(row);
        });
    })
    .catch(error => console.error('Error fetching technician data:', error));

    document.getElementById('Technicians')

    // Autofill button for testing
    // document.getElementById('autofill-btn').addEventListener('click', function() {
    //     document.getElementById('show-date').valueAsDate = new Date();
    //     document.getElementById('show-number').value = '12345';
    //     document.getElementById('show-name').value = 'Test Show';
    //     document.getElementById('venue').value = 'Concert Hall';
    //     document.getElementById('roof-setting').value = 'Full Rig';
    //     document.getElementById('roof-setting').dispatchEvent(new Event('change'));
    //     document.getElementById('lux-reading').checked = true;
    //     document.getElementById('lux-reading').dispatchEvent(new Event('change'));
        
    //     // Populate lux readings after table renders
    //     setTimeout(() => {
    //         document.querySelector('#lux-readings-table tbody tr:nth-child(1) td:nth-child(2) input').value = '500';
    //         document.querySelector('#lux-readings-table tbody tr:nth-child(1) td:nth-child(3) input').value = '600';
    //         document.querySelector('#lux-readings-table tbody tr:nth-child(2) td:nth-child(2) input').value = '700';
    //         document.querySelector('#lux-readings-table tbody tr:nth-child(2) td:nth-child(3) input').value = '500';
    //     }, 100);
        
    //     document.querySelector('#times-table-body tr:nth-child(1) td:nth-child(1) input').value = '10:00';
    //     document.querySelector('#times-table-body tr:nth-child(1) td:nth-child(2) input').value = '17:00';
        
    //     // Add a new row to times table and populate it
    //     document.getElementById('add-time-row').click();
    //     setTimeout(() => {
    //         const timeRows = document.querySelectorAll('#times-table-body tr');
    //         const lastRow = timeRows[timeRows.length - 1];
    //         const timeInputs = lastRow.querySelectorAll('input[type="time"]');
    //         if (timeInputs[0]) timeInputs[0].value = '14:00';
    //         if (timeInputs[1]) timeInputs[1].value = '18:30';
    //     }, 100);
        
    //     document.getElementById('comments').value = 'Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.\n\n Lorem Ipsum is simply dummy text of the printing and typesetting industry. Lorem Ipsum has been the industry\'s standard dummy text ever since 1966, when designers at Letraset and James Mosley, the librarian at St Bride Printing Library in London, took a 1914 Cicero translation and scrambled it to make dummy text for Letraset\'s Body Type sheets. It has survived not only many decades, but also the leap into electronic typesetting, remaining essentially unchanged. It was popularised thanks to these sheets and more recently with desktop publishing software like Aldus PageMaker and Microsoft Word including versions of Lorem Ipsum.';
    //     document.getElementById('Technicians').value = 'Test Technician';
    //     document.getElementById('Freelancers').value = 'Test Freelancer 1, Test Freelancer 2';

    //     // Select equipment from each section with different quantities
    //     // AV section - check 2 items (indices 0, 2)
    //     const avCheckboxes = document.querySelectorAll('#avCollapse input[type="checkbox"]');
    //     if (avCheckboxes[0]) {
    //         avCheckboxes[0].checked = true;
    //         avCheckboxes[0].dispatchEvent(new Event('change'));
    //         const numberInput = avCheckboxes[0].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '2';
    //     }
    //     if (avCheckboxes[2]) {
    //         avCheckboxes[2].checked = true;
    //         avCheckboxes[2].dispatchEvent(new Event('change'));
    //         const numberInput = avCheckboxes[2].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '1';
    //     }

    //     // Lighting section - check 3 items (indices 0, 1, 3)
    //     const lightingCheckboxes = document.querySelectorAll('#lightingCollapse input[type="checkbox"]');
    //     if (lightingCheckboxes[0]) {
    //         lightingCheckboxes[0].checked = true;
    //         lightingCheckboxes[0].dispatchEvent(new Event('change'));
    //         const numberInput = lightingCheckboxes[0].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '5';
    //     }
    //     if (lightingCheckboxes[1]) {
    //         lightingCheckboxes[1].checked = true;
    //         lightingCheckboxes[1].dispatchEvent(new Event('change'));
    //         const numberInput = lightingCheckboxes[1].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '3';
    //     }
    //     if (lightingCheckboxes[3]) {
    //         lightingCheckboxes[3].checked = true;
    //         lightingCheckboxes[3].dispatchEvent(new Event('change'));
    //         const numberInput = lightingCheckboxes[3].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '2';
    //     }

    //     // Sound section - check 2 items (indices 0, 2)
    //     const soundCheckboxes = document.querySelectorAll('#soundCollapse input[type="checkbox"]');
    //     if (soundCheckboxes[0]) {
    //         soundCheckboxes[0].checked = true;
    //         soundCheckboxes[0].dispatchEvent(new Event('change'));
    //         const numberInput = soundCheckboxes[0].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '4';
    //     }
    //     if (soundCheckboxes[2]) {
    //         soundCheckboxes[2].checked = true;
    //         soundCheckboxes[2].dispatchEvent(new Event('change'));
    //         const numberInput = soundCheckboxes[2].closest('div.d-flex').querySelector('input[type="number"]');
    //         if (numberInput) numberInput.value = '1';
    //     }

    //     // Save all autofilled data after a delay to ensure DOM updates complete
    //     setTimeout(() => {
    //         saveFormData();
    //     }, 300);
    // });

    // Clear all entries button
    document.getElementById('clear-form-btn').addEventListener('click', function() {
        if (confirm('Are you sure you want to clear all entries? This cannot be undone.')) {
            // Clear all form fields
            document.getElementById('show-date').value = '';
            document.getElementById('show-number').value = '';
            document.getElementById('show-name').value = '';
            document.getElementById('venue').value = 'Concert Hall';
            selectedPA = '';
            if (equipmentData['Concert Hall']) {
                document.getElementById('venue').dispatchEvent(new Event('change'));
            }
            document.getElementById('other-venue').value = '';
            document.getElementById('roof-setting').value = '';
            document.getElementById('lux-reading').checked = false;
            document.getElementById('comments').value = '';
            selectedTechnicians = [];
            document.querySelectorAll('#techniciansCollapse input').forEach(input => {
                input.checked = false;
            });
            document.getElementById('Freelancers').value = '';
            document.getElementById('washup-meeting').checked = false;

            // Uncheck all equipment checkboxes
            document.querySelectorAll('#equipmentAccordion input[type="checkbox"]').forEach(checkbox => {
                checkbox.checked = false;
                checkbox.dispatchEvent(new Event('change'));
            });

            // Reset times table to single row
            const timesTableBody = document.getElementById('times-table-body');
            while (timesTableBody.rows.length > 1) {
                timesTableBody.removeChild(timesTableBody.lastElementChild);
            }
            const firstRow = timesTableBody.rows[0];
            const timeInputs = firstRow.querySelectorAll('input[type="time"]');
            timeInputs[0].value = '';
            timeInputs[1].value = '';

            // Reset lux readings
            document.querySelectorAll('#lux-readings-table tbody tr').forEach(row => {
                const inputs = row.querySelectorAll('input[type="number"]');
                inputs[0].value = '';
                inputs[1].value = '';
            });

            // Clear localStorage
            clearFormData();
            console.log('Form cleared by user');
        }
    });

    // Handle form submission
    document.querySelector('form').addEventListener('submit', async function(e) {
        e.preventDefault();

        if (selectedTechnicians.length === 0) {
            bootstrap.Collapse.getOrCreateInstance(
                document.getElementById('techniciansCollapse')
            ).show();
            alert('Please select at least one technician.');
            return;
        }
        
        // Get Form Values
        const showDate = document.getElementById('show-date').value;
        const showNumber = document.getElementById('show-number').value;
        const showName = document.getElementById('show-name').value;
        const venue = document.getElementById('venue').value;
        const roofSetting = document.getElementById('roof-setting').value;
        const luxReading = document.getElementById('lux-reading').checked;
        const luxReadings = [];
        if (luxReading) {
            const luxReadingRows = document.querySelectorAll('#lux-reading-container tbody tr');
            luxReadingRows.forEach(row => {
                const stageRight = row.cells[1].querySelector('input').value;
                const stageLeft = row.cells[2].querySelector('input').value;
                luxReadings.push({ stageRight, stageLeft });
            });
        }
        const times = [];
        const timeRows = document.querySelectorAll('#times-table-body tr');
        timeRows.forEach(row => {
            const startTime = row.cells[0].querySelector('input').value;
            const endTime = row.cells[1].querySelector('input').value;
            times.push({ startTime, endTime });
        });
        const equipment = collectEquipmentData();
        const comments = document.getElementById('comments').value;
        const technicians = selectedTechnicians.join(', ');
        const freelancers = document.getElementById('Freelancers').value;
        const washupMeeting = document.getElementById('washup-meeting').checked;

        function collectEquipmentData() {
            const equipment = {
                av: [],
                lighting: [],
                sound: []
            };

            if (venue === 'Concert Hall' && selectedPA) {
                equipment.sound.push({ name: selectedPA, quantity: null });
            }

            function processContainer(containerId, categoryKey) {
                const container = document.querySelector(`#${containerId} .accordion-body`);
                const rows = container.querySelectorAll('div.d-flex');
                
                rows.forEach(row => {
                    // Check for checkbox (standard equipment)
                    const checkbox = row.querySelector('input[type="checkbox"]');
                    if (checkbox && checkbox.checked) {
                        const numberInput = row.querySelector('input[type="number"]');
                        equipment[categoryKey].push({
                            name: checkbox.value,
                            quantity: numberInput ? parseInt(numberInput.value) : null
                        });
                    }
                    
                    // Check for text input (custom "Other" equipment)
                    const textInput = row.querySelector('input[type="text"]');
                    if (textInput && textInput.value.trim()) {
                        const numberInput = row.querySelector('input[type="number"]');
                        equipment[categoryKey].push({
                            name: textInput.value,
                            quantity: numberInput ? parseInt(numberInput.value) : 1
                        });
                    }
                });
            }
            
            processContainer('avCollapse', 'av');
            processContainer('lightingCollapse', 'lighting');
            processContainer('soundCollapse', 'sound');
            
            return equipment;
        }

        console.log({
            showDate,
            showNumber,
            showName,
            venue,
            roofSetting,
            luxReading,
            luxReadings,
            times,
            equipment,
            comments,
            technicians,
            freelancers,
            washupMeeting
        })

        const pdf = new window.jspdf.jsPDF();

        let currentY = 20;

        pdf.setFontSize(20);
        pdf.text('Music Tech Show Report', 105, currentY, { align: 'center' });
        currentY += 10;

        if (venue === 'Concert Hall' && roofSetting) {
            pdf.autoTable({
                startY: currentY,
                styles: {
                    lineWidth: 0,
                    fillColor: [255, 255, 255],
                    fontSize: 12,
                    textColor: [0, 0, 0],
                    cellPadding: 0
                },
                alternateRowStyles: {
                    lineWidth: 0,
                    fillColor: [255, 255, 255],
                    cellPadding: 0
                },
                body: [
                    ["Show Number:", showNumber, "     ", "     ", "Show Name:", showName, "     ", "     "],
                    ["Venue:", venue, "     ", "     ", "Show Date:", showDate, "     ", "     "],
                    ["Roof Setting:", roofSetting, "     ", "     ", "     ", "     ", "     ", "     "],
                ]
            });
        } else {
            pdf.autoTable({
                startY: currentY,
                styles: {
                    lineWidth: 0,
                    fillColor: [255, 255, 255],
                    fontSize: 12,
                    textColor: [0, 0, 0],
                    cellPadding: 0
                },
                alternateRowStyles: {
                    lineWidth: 0,
                    fillColor: [255, 255, 255],
                    cellPadding: 0
                },
                body: [
                    ["Show Number:", showNumber, "     ", "     ", "Show Name:", showName, "     ", "     "],
                    ["Venue:", venue, "     ", "     ", "Show Date:", showDate, "     ", "     "],
                ]
            });
        }

        currentY = pdf.lastAutoTable ? pdf.lastAutoTable.finalY + 10 : currentY;

        pdf.setFontSize(12);

        // Add headings side-by-side
        pdf.text('Timings:', 15, currentY);
        if (venue === 'Concert Hall' && luxReading) {
            pdf.text('Lux Readings:', 110, currentY);
        }
        currentY += 2;

        // Times table on LEFT side
        pdf.autoTable({
            startY: currentY,
            margin: { left: 15, right: 110 },
            columnStyles: {
                0: { cellWidth: 40, halign: 'center' },
                1: { cellWidth: 40, halign: 'center' }
            },
            headStyles: {
                halign: 'center',
                cellPadding: 1,
            },
            styles: {
                lineWidth: 0.5,
                lineColor: [0, 0, 0],
                fillColor: [255, 255, 255],
                fontSize: 11,
                textColor: [0, 0, 0],
                cellPadding: 1
            },
            alternateRowStyles: {
                lineWidth: 0.5,
                lineColor: [0, 0, 0],
                cellPadding: 1
            },
            head: [["Time Up", "Time Down"]],
            body: times.map(time => [time.startTime, time.endTime])
        });

        const timesTableY = pdf.lastAutoTable.finalY;

        // Lux Readings table on RIGHT side, same startY as times table
        if (venue === 'Concert Hall' && luxReading) {
            pdf.autoTable({
                startY: currentY,
                margin: { left: 110, right: 15 },
                columnStyles: {
                    0: { halign: 'center' },
                    1: { halign: 'center' },
                    2: { halign: 'center' }
                },
                headStyles: {
                    halign: 'center',
                    cellPadding: 1
                },
                styles: {
                    lineWidth: 0.5,
                    lineColor: [0, 0, 0],
                    fillColor: [255, 255, 255],
                    fontSize: 11,
                    textColor: [0, 0, 0],
                    cellPadding: 1
                },
                alternateRowStyles: {
                    lineWidth: 0.5,
                    lineColor: [0, 0, 0],
                    cellPadding: 1
                },
                head: [["", "Stage Left", "Stage Right"]],
                body: [
                    ["Rehearsal:", luxReadings[0].stageLeft, luxReadings[0].stageRight],
                    ["Show:", luxReadings[1].stageLeft, luxReadings[1].stageRight],
                ]
            });
            const luxTableY = pdf.lastAutoTable.finalY;
            currentY = Math.max(timesTableY, luxTableY) + 10;
        } else {
            currentY = timesTableY + 15;
            if (venue === 'Concert Hall') {
                pdf.text(`Roof Setting: ${roofSetting}`, 15, currentY);
                currentY += 10;
            }
        }

        pdf.text('Equipment:', 15, currentY);
        currentY += 3;

        // Prepare equipment data for 3-column table
        const maxRows = Math.max(
            equipment.av.length || 1,
            equipment.lighting.length || 1,
            equipment.sound.length || 1
        );

        const tableBody = [];
        for (let i = 0; i < maxRows; i++) {
            const avItem = equipment.av[i];
            const lightingItem = equipment.lighting[i];
            const soundItem = equipment.sound[i];
            
            tableBody.push([
                avItem ? `${avItem.name}${avItem.quantity ? ` (${avItem.quantity})` : ''}` : '',
                lightingItem ? `${lightingItem.name}${lightingItem.quantity ? ` (${lightingItem.quantity})` : ''}` : '',
                soundItem ? `${soundItem.name}${soundItem.quantity ? ` (${soundItem.quantity})` : ''}` : ''
            ]);
        }

        // If a column is empty, replace first row with "N/A"
        if (equipment.av.length === 0) tableBody[0][0] = 'N/A';
        if (equipment.lighting.length === 0) tableBody[0][1] = 'N/A';
        if (equipment.sound.length === 0) tableBody[0][2] = 'N/A';

        pdf.autoTable({
            startY: currentY,
            margin: { left: 15, right: 10 },
            columnStyles: {
                0: { cellWidth: 70, halign: 'left' },
                1: { cellWidth: 70, halign: 'left' },
                2: { cellWidth: 70, halign: 'left' }
            },
            headStyles: {
                halign: 'left',
                fontStyle: 'bold',
                textColor: [0, 0, 0],
                fillColor: [255, 255, 255],
                lineWidth: 0,
                cellPadding: 1
            },
            styles: {
                lineWidth: 0,
                fillColor: [255, 255, 255],
                fontSize: 12,
                textColor: [0, 0, 0],
                cellPadding: 0
            },
            alternateRowStyles: {
                lineWidth: 0,
                fillColor: [255, 255, 255],
                textColor: [0, 0, 0],
                cellPadding: 0
            },
            head: [['AV', 'Lighting', 'Sound']],
            body: tableBody
        });

        currentY = pdf.lastAutoTable.finalY + 10;

        pdf.text('Comments:', 15, currentY);
        currentY += 5;

        const lines = pdf.splitTextToSize(comments, 180);  // 180mm width
        const maxY = 270;  // Near bottom of page

        lines.forEach(line => {
            if (currentY > maxY) {
                pdf.addPage();
                currentY = 20;
            }
            pdf.text(line, 15, currentY);
            currentY += 5;
        });

        currentY += 10; 

        pdf.setFont(undefined, 'bolditalic');
        pdf.text('Technicians:', 15, currentY);
        pdf.setFont(undefined, 'italic');
        pdf.text(technicians, 60, currentY);
        
        currentY += 10;
        
        pdf.setFont(undefined, 'bolditalic');
        pdf.text('Freelancers:', 15, currentY);
        pdf.setFont(undefined, 'italic');
        pdf.text(freelancers, 60, currentY);

        currentY += 10;

        if (washupMeeting) {
            pdf.setFont(undefined, 'bolditalic');
            pdf.text('Washup Meeting Required', 15, currentY);
        } else {
            pdf.setFont(undefined, 'bolditalic');
            pdf.text('Washup Meeting Not Required', 15, currentY);
        }

        currentY += 10;

        pdf.setFont(undefined, 'normal');

        /*
        // Prepare email data
        const emailSubject = `Show Report - ${showName} (${showDate})`;
        const emailBody = `<p>Show report for <strong>${showName}</strong></p>
            <p><strong>Show Details:</strong></p>
            <ul>
                <li>Date: ${showDate}</li>
                <li>Show Number: ${showNumber}</li>
                <li>Venue: ${venue}</li>
            </ul>
            <p>Please find the full show report attached.</p>`;

        // Try to send via email, fallback to download
        const authenticated = await authenticateWithMicrosoft();
        if (authenticated) {
            const emailSent = await sendEmailViaGraph(pdf, showName, emailSubject, emailBody);

            if (emailSent) {
                clearFormData();
                alert('Show report sent successfully!');
                return;
            } else {
                alert('Email send failed. Downloading PDF instead.');
            }
        } else {
            console.log('Microsoft Graph authentication not available. Falling back to PDF download.');
        }
        */

        const pdfFilename = `${showName.toLowerCase().split(' ').join('_')}_show_report.pdf`;

        if (navigator.share && navigator.canShare) {
            const pdfFile = new File([pdf.output('blob')], pdfFilename, {
                type: 'application/pdf'
            });

            if (navigator.canShare({ files: [pdfFile] })) {
                try {
                    await navigator.share({
                        files: [pdfFile],
                        title: `${showName} Show Report`
                    });
                    clearFormData();
                    return;
                } catch (error) {
                    if (error instanceof DOMException && error.name === 'AbortError') {
                        return;
                    }

                    console.error('Unable to share PDF:', error);
                    alert('Could not open the share sheet. Downloading the PDF instead.');
                }
            }
        }

        pdf.save(pdfFilename);
        clearFormData();
    });
});

