// PD Report Form JavaScript with Word Document Generation
const docx = window.docx;
class PDReportForm {
    constructor() {
        this.form = document.getElementById('pdForm');
        this.progressFill = document.getElementById('progressFill');
        this.progressText = document.getElementById('progressText');
        this.submitBtn = document.getElementById('submit_btn');
        this.modal = document.getElementById('success_modal');
        
        this.totalSections = 25;
        this.loanCounter = 0;
        
        this.init();
    }

    init() {
        // Wait a bit for the DOM to be fully ready
        setTimeout(() => {
            this.setupEventListeners();
            this.setupConditionalFields();
            this.updateProgress();
            this.addInitialLoanEntry();
            this.setDefaultDateTime();
        }, 100);
    }

    setupEventListeners() {
        // Form submission
        this.form.addEventListener('submit', (e) => this.handleSubmit(e));
        
        // Progress tracking
        this.form.addEventListener('input', (e) => {
            this.updateProgress();
            this.validateField(e.target);
        });
        
        this.form.addEventListener('change', (e) => {
            this.updateProgress();
            this.validateField(e.target);
        });
        
        // Add loan button
        const addLoanBtn = document.getElementById('add_loan_btn');
        if (addLoanBtn) {
            addLoanBtn.addEventListener('click', (e) => {
                e.preventDefault();
                this.addLoanEntry();
            });
        }
        
        // Modal buttons
        const newFormBtn = document.getElementById('new_form_btn');
        const closeModalBtn = document.getElementById('close_modal_btn');
        
        if (newFormBtn) {
            newFormBtn.addEventListener('click', () => this.startNewForm());
        }
        
        if (closeModalBtn) {
            closeModalBtn.addEventListener('click', () => this.closeModal());
        }
        
        // Close modal on backdrop click
        this.modal.addEventListener('click', (e) => {
            if (e.target === this.modal) this.closeModal();
        });
    }

    setupConditionalFields() {
        // Firm type conditional fields
        const firmTypeSelect = document.getElementById('firm_type');
        if (firmTypeSelect) {
            firmTypeSelect.addEventListener('change', (e) => {
                const showFields = e.target.value === 'Partnership' || e.target.value === 'Pvt. Ltd.';
                
                const directorFields = document.getElementById('director_fields');
                const shareholding1Field = document.getElementById('shareholding_1_field');
                const director2Fields = document.getElementById('director_2_fields');
                const shareholding2Field = document.getElementById('shareholding_2_field');
                
                if (directorFields) directorFields.style.display = showFields ? 'block' : 'none';
                if (shareholding1Field) shareholding1Field.style.display = showFields ? 'block' : 'none';
                if (director2Fields) director2Fields.style.display = showFields ? 'block' : 'none';
                if (shareholding2Field) shareholding2Field.style.display = showFields ? 'block' : 'none';
                
                console.log('Firm type changed:', e.target.value, 'Show fields:', showFields);
            });
        }

        // Premises type conditional field
        const premisesTypeSelect = document.getElementById('premises_type');
        if (premisesTypeSelect) {
            premisesTypeSelect.addEventListener('change', (e) => {
                const rentField = document.getElementById('rent_field');
                const showRentField = e.target.value === 'Leased';
                
                if (rentField) {
                    rentField.style.display = showRentField ? 'block' : 'none';
                }
                
                console.log('Premises type changed:', e.target.value, 'Show rent field:', showRentField);
            });
        }
    }

    setDefaultDateTime() {
        const now = new Date();
        const today = now.toISOString().split('T')[0];
        const currentTime = now.toTimeString().slice(0, 5);
        const currentDateTime = new Date(now.getTime() - now.getTimezoneOffset() * 60000).toISOString().slice(0, 16);
        
        // Set PD Report Date to today
        const pdDateField = document.getElementById('pd_date');
        if (pdDateField && !pdDateField.value) {
            pdDateField.value = today;
        }
        
        // Set Visit Time to current time
        const visitTimeField = document.getElementById('visit_time');
        if (visitTimeField && !visitTimeField.value) {
            visitTimeField.value = currentTime;
        }
        
        // Set Interview Date and Time to current
        const interviewDateTimeField = document.getElementById('interview_datetime');
        if (interviewDateTimeField && !interviewDateTimeField.value) {
            interviewDateTimeField.value = currentDateTime;
        }
    }

    addInitialLoanEntry() {
        this.addLoanEntry();
    }

    addLoanEntry() {
        this.loanCounter++;
        const loanContainer = document.getElementById('loan_container');
        
        if (!loanContainer) {
            console.error('Loan container not found');
            return;
        }
        
        const loanEntry = document.createElement('div');
        loanEntry.className = 'loan-entry';
        loanEntry.innerHTML = `
            <h4>
                Existing Loan ${this.loanCounter}
                ${this.loanCounter > 1 ? '<button type="button" class="remove-loan-btn" data-loan-id="' + this.loanCounter + '">Remove</button>' : ''}
            </h4>
            <div class="form-group">
                <label class="form-label" for="loan_${this.loanCounter}_bank">Bank Name</label>
                <input type="text" class="form-control" id="loan_${this.loanCounter}_bank" name="loan_${this.loanCounter}_bank">
            </div>
            <div class="form-group">
                <label class="form-label" for="loan_${this.loanCounter}_type">Loan Type</label>
                <input type="text" class="form-control" id="loan_${this.loanCounter}_type" name="loan_${this.loanCounter}_type">
            </div>
            <div class="form-group">
                <label class="form-label" for="loan_${this.loanCounter}_amount">Loan Amount in Rs.</label>
                <input type="number" class="form-control" id="loan_${this.loanCounter}_amount" name="loan_${this.loanCounter}_amount" min="0">
            </div>
            <div class="form-group">
                <label class="form-label" for="loan_${this.loanCounter}_emi">EMI/Interest in Rs.</label>
                <input type="number" class="form-control" id="loan_${this.loanCounter}_emi" name="loan_${this.loanCounter}_emi" min="0">
            </div>
            <div class="form-group">
                <label class="form-label" for="loan_${this.loanCounter}_outstanding">Outstanding Amount in Rs.</label>
                <input type="number" class="form-control" id="loan_${this.loanCounter}_outstanding" name="loan_${this.loanCounter}_outstanding" min="0">
            </div>
        `;
        
        loanContainer.appendChild(loanEntry);
        
        // Add event listener for remove button
        if (this.loanCounter > 1) {
            const removeBtn = loanEntry.querySelector('.remove-loan-btn');
            if (removeBtn) {
                removeBtn.addEventListener('click', (e) => {
                    e.preventDefault();
                    this.removeLoanEntry(removeBtn);
                });
            }
        }
        
        console.log('Added loan entry #', this.loanCounter);
        this.updateProgress();
    }

    removeLoanEntry(button) {
        const loanEntry = button.closest('.loan-entry');
        if (loanEntry) {
            loanEntry.remove();
            console.log('Removed loan entry');
            this.updateProgress();
        }
    }

    validateField(field) {
        // Remove previous error state
        field.classList.remove('error');
        const existingError = field.parentNode.querySelector('.error-message');
        if (existingError) {
            existingError.remove();
        }

        // Check if field is required and empty
        if (field.hasAttribute('required') && !field.value.trim()) {
            field.classList.add('error');
            return false;
        }

        // Validate specific field types
        if (field.id === 'pan_card_number' && field.value && !this.isValidPAN(field.value)) {
            field.classList.add('error');
            this.showFieldError(field, 'PAN must be in format AAAAA9999A');
            return false;
        }

        if (field.id === 'aadhar_card_number' && field.value && !this.isValidAadhaar(field.value)) {
            field.classList.add('error');
            this.showFieldError(field, 'Aadhaar must be 12 digits');
            return false;
        }

        field.classList.add('valid');
        return true;
    }

    showFieldError(field, message) {
        const errorMsg = document.createElement('div');
        errorMsg.className = 'error-message';
        errorMsg.textContent = message;
        field.parentNode.appendChild(errorMsg);
    }

    updateProgress() {
        const allInputs = this.form.querySelectorAll('input[required], select[required], textarea[required]');
        const filledInputs = Array.from(allInputs).filter(input => {
            if (input.type === 'checkbox' || input.type === 'radio') {
                return input.checked;
            }
            return input.value.trim() !== '';
        });

        const progress = allInputs.length > 0 ? (filledInputs.length / allInputs.length) * 100 : 0;
        this.progressFill.style.width = `${progress}%`;
        this.progressText.textContent = `${Math.round(progress)}% Complete`;
    }

    validateForm() {
        const requiredFields = this.form.querySelectorAll('input[required], select[required], textarea[required]');
        let isValid = true;
        const errors = [];

        // Clear previous errors
        document.querySelectorAll('.error-message').forEach(msg => msg.remove());
        document.querySelectorAll('.form-control.error').forEach(field => field.classList.remove('error'));

        requiredFields.forEach(field => {
            if (!field.value.trim()) {
                isValid = false;
                field.classList.add('error');
                
                const errorMsg = document.createElement('div');
                errorMsg.className = 'error-message';
                errorMsg.textContent = 'This field is required';
                field.parentNode.appendChild(errorMsg);
                
                errors.push(`${field.name || field.id} is required`);
            }
        });

        // Validate PAN format
        const panField = document.getElementById('pan_card_number');
        if (panField && panField.value && !this.isValidPAN(panField.value)) {
            isValid = false;
            panField.classList.add('error');
            this.showFieldError(panField, 'PAN must be in format AAAAA9999A');
            errors.push('Invalid PAN format');
        }

        // Validate Aadhaar format
        const aadhaarField = document.getElementById('aadhar_card_number');
        if (aadhaarField && aadhaarField.value && !this.isValidAadhaar(aadhaarField.value)) {
            isValid = false;
            aadhaarField.classList.add('error');
            this.showFieldError(aadhaarField, 'Aadhaar must be 12 digits');
            errors.push('Invalid Aadhaar format');
        }

        if (!isValid) {
            // Scroll to first error
            const firstError = document.querySelector('.form-control.error');
            if (firstError) {
                firstError.scrollIntoView({ behavior: 'smooth', block: 'center' });
                firstError.focus();
            }
        }

        return { isValid, errors };
    }

    isValidPAN(pan) {
        const panRegex = /^[A-Z]{5}[0-9]{4}[A-Z]{1}$/;
        return panRegex.test(pan);
    }

    isValidAadhaar(aadhaar) {
        const aadhaarRegex = /^[0-9]{12}$/;
        return aadhaarRegex.test(aadhaar.replace(/\s/g, ''));
    }

    collectFormData() {
        const formData = new FormData(this.form);
        const data = {};
        
        // Convert FormData to object
        for (let [key, value] of formData.entries()) {
            data[key] = value;
        }

        // Group loans
        const loans = [];
        for (let i = 1; i <= this.loanCounter; i++) {
            if (data[`loan_${i}_bank`] || data[`loan_${i}_type`] || data[`loan_${i}_amount`]) {
                const loan = {
                    bank: data[`loan_${i}_bank`] || '',
                    type: data[`loan_${i}_type`] || '',
                    amount: data[`loan_${i}_amount`] || '',
                    emi: data[`loan_${i}_emi`] || '',
                    outstanding: data[`loan_${i}_outstanding`] || ''
                };
                loans.push(loan);
            }
        }

        return { ...data, loans };
    }

    async generateWordDocument(data) {
        try {
            // Check if docx library is available
            if (typeof docx === 'undefined') {
                throw new Error('Document generation library not available');
            }

            // Create document sections
            const sections = this.createDocumentSections(data);
            
            // Create the document
            const doc = new docx.Document({
                sections: [{
                    properties: {
                        page: {
                            margin: {
                                top: 720,
                                right: 720,
                                bottom: 720,
                                left: 720,
                            },
                        },
                    },
                    children: sections,
                }],
            });

            // Generate and download
            const buffer = await docx.Packer.toBlob(doc);
            const fileName = `PD_Report_${data.applicant_name || 'Unknown'}_${new Date().toISOString().split('T')[0]}.docx`;
            
            // Use FileSaver to download
            if (typeof saveAs !== 'undefined') {
                saveAs(buffer, fileName);
            } else {
                // Fallback download method
                const url = URL.createObjectURL(buffer);
                const a = document.createElement('a');
                a.href = url;
                a.download = fileName;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }
            
            return true;
        } catch (error) {
            console.error('Error generating Word document:', error);
            throw error;
        }
    }

    createDocumentSections(data) {
        const sections = [];
        
        // Header
        sections.push(
            new docx.Paragraph({
                children: [
                    new docx.TextRun({
                        text: "PERSONAL DISCUSSION (PD) REPORT",
                        bold: true,
                        size: 32,
                    }),
                ],
                alignment: docx.AlignmentType.CENTER,
                spacing: { after: 200 },
            }),
            new docx.Paragraph({
                children: [
                    new docx.TextRun({
                        text: "Ratnadeep Sethi & Associates",
                        bold: true,
                        size: 24,
                    }),
                ],
                alignment: docx.AlignmentType.CENTER,
                spacing: { after: 400 },
            })
        );

        // Basic Information
        sections.push(...this.createSection("BASIC INFORMATION", [
            { label: "PD Report Date", value: data.pd_date || 'N/A' },
            { label: "Applicant Name", value: data.applicant_name || 'N/A' },
            { label: "Visit Time", value: data.visit_time || 'N/A' },
        ]));

        // Applicant Profile
        const familyMembers = [
            data.family_member_1,
            data.family_member_2,
            data.family_member_3,
            data.family_member_4
        ].filter(member => member && member.trim()).join(', ') || 'N/A';

        sections.push(...this.createSection("APPLICANT PROFILE", [
            { label: "Age", value: data.applicant_age || 'N/A' },
            { label: "Education", value: data.applicant_education || 'N/A' },
            { label: "Educational Institution", value: data.educational_institution || 'N/A' },
            { label: "Business Experience (Years)", value: data.business_experience || 'N/A' },
            { label: "Total Family Members", value: data.total_family_members || 'N/A' },
            { label: "Family Members Details", value: familyMembers },
        ]));

        // Co-applicant Details
        if (data.co_applicant_name || data.co_applicant_age || data.co_applicant_education) {
            sections.push(...this.createSection("CO-APPLICANT DETAILS", [
                { label: "Name", value: data.co_applicant_name || 'N/A' },
                { label: "Age", value: data.co_applicant_age || 'N/A' },
                { label: "Education & Occupation", value: data.co_applicant_education || 'N/A' },
            ]));
        }

        // Firm Details
        sections.push(...this.createSection("FIRM DETAILS", [
            { label: "Firm Name", value: data.firm_name || 'N/A' },
            { label: "Firm Type", value: data.firm_type || 'N/A' },
            ...(data.director_1_name ? [{ label: "Director/Partner 1", value: `${data.director_1_name} (${data.director_1_shareholding || 0}%)` }] : []),
            ...(data.director_2_name ? [{ label: "Director/Partner 2", value: `${data.director_2_name} (${data.director_2_shareholding || 0}%)` }] : []),
        ]));

        // Business Details
        sections.push(...this.createSection("BUSINESS DETAILS", [
            { label: "Business Address", value: data.business_address || 'N/A' },
            { label: "Premises Type", value: data.premises_type || 'N/A' },
            { label: "Business Area (sq. ft.)", value: data.business_area || 'N/A' },
            ...(data.monthly_rent ? [{ label: "Monthly Rent (Rs.)", value: data.monthly_rent }] : []),
            { label: "Operating Since (Years)", value: data.operating_since || 'N/A' },
            { label: "Operating Hours", value: data.operating_hours || 'N/A' },
            { label: "Weekly Off Days", value: data.weekly_off || 'N/A' },
            { label: "Nature of Business", value: data.nature_of_business || 'N/A' },
            { label: "Business Type", value: data.business_type || 'N/A' },
            { label: "Annual Turnover (Rs. Lacs)", value: data.annual_turnover || 'N/A' },
            { label: "Net Profit Margin (%)", value: data.net_profit_margin || 'N/A' },
        ]));

        // Continue with other sections...
        sections.push(...this.createSection("FINAL ASSESSMENT", [
            { label: "PD Status", value: data.pd_status || 'N/A' },
        ]));

        // Interviewer Details
        sections.push(...this.createSection("INTERVIEWER DETAILS", [
            { label: "Name", value: data.interviewer_name || 'N/A' },
            { label: "Interview Date/Time", value: data.interview_datetime || 'N/A' },
        ]));

        // Footer
        sections.push(
            new docx.Paragraph({
                children: [
                    new docx.TextRun({
                        text: `Report Generated: ${new Date().toLocaleString()}`,
                        italics: true,
                        size: 20,
                    }),
                ],
                alignment: docx.AlignmentType.CENTER,
                spacing: { before: 400 },
            }),
            new docx.Paragraph({
                children: [
                    new docx.TextRun({
                        text: "\n\nSignature: _______________________",
                        size: 22,
                    }),
                ],
                spacing: { before: 400 },
            })
        );

        return sections;
    }

    createSection(title, items) {
        const sections = [];
        
        // Section title
        sections.push(
            new docx.Paragraph({
                children: [
                    new docx.TextRun({
                        text: title,
                        bold: true,
                        size: 24,
                    }),
                ],
                spacing: { before: 300, after: 100 },
            })
        );

        // Section items
        items.forEach(item => {
            sections.push(
                new docx.Paragraph({
                    children: [
                        new docx.TextRun({
                            text: `${item.label}: `,
                            bold: true,
                            size: 22,
                        }),
                        new docx.TextRun({
                            text: String(item.value),
                            size: 22,
                        }),
                    ],
                    spacing: { after: 80 },
                })
            );
        });

        return sections;
    }

    async handleSubmit(e) {
        e.preventDefault();
        
        console.log('Form submitted');
        
        // Show loading state
        this.submitBtn.classList.add('loading');
        this.submitBtn.disabled = true;
        const originalText = this.submitBtn.textContent;
        this.submitBtn.textContent = 'Generating Document...';

        try {
            // Validate form
            const validation = this.validateForm();
            
            if (!validation.isValid) {
                alert(`Please fill in all required fields before generating the document.\n\nMissing fields:\n${validation.errors.slice(0, 5).join('\n')}${validation.errors.length > 5 ? '\n...and more' : ''}`);
                return;
            }

            // Collect form data
            const formData = this.collectFormData();
            console.log('Form data collected:', Object.keys(formData));
            
            // Check if we have required libraries
            if (typeof docx === 'undefined') {
                throw new Error('Document generation library not loaded. Please refresh the page and try again.');
            }
            
            // Generate Word document
            await this.generateWordDocument(formData);
            
            console.log('Document generated successfully');
            
            // Show success modal
            this.showModal();
            
        } catch (error) {
            console.error('Error generating document:', error);
            
            let errorMessage = 'An error occurred while generating the Word document.';
            if (error.message.includes('library not loaded')) {
                errorMessage = 'Document generation library not loaded. Please refresh the page and try again.';
            } else if (error.message.includes('library not available')) {
                errorMessage = 'Document generation feature is not available. Please try downloading as text instead.';
            }
            
            alert(errorMessage);
        } finally {
            this.submitBtn.classList.remove('loading');
            this.submitBtn.disabled = false;
            this.submitBtn.textContent = originalText;
        }
    }

    showModal() {
        this.modal.classList.remove('hidden');
        document.body.style.overflow = 'hidden';
    }

    closeModal() {
        this.modal.classList.add('hidden');
        document.body.style.overflow = 'auto';
    }

    startNewForm() {
        if (confirm('Are you sure you want to start a new form? All current data will be lost.')) {
            this.form.reset();
            this.closeModal();
            this.setDefaultDateTime();
            
            // Remove all loan entries and add initial one
            const loanContainer = document.getElementById('loan_container');
            if (loanContainer) {
                loanContainer.innerHTML = '';
            }
            this.loanCounter = 0;
            this.addInitialLoanEntry();
            
            // Reset conditional fields
            document.querySelectorAll('.conditional-field').forEach(field => {
                field.style.display = 'none';
            });
            
            this.updateProgress();
            window.scrollTo({ top: 0, behavior: 'smooth' });
        }
    }
}

// Global reference for remove loan functionality
let pdForm;

// Initialize the form when DOM is loaded
document.addEventListener('DOMContentLoaded', function() {
    console.log('DOM loaded, initializing PD Form...');
    
    // Check if required libraries are loaded
    if (typeof docx === 'undefined') {
        console.warn('docx library not loaded');
        var warning = document.getElementById('docx-warning');
        if (warning) warning.style.display = 'block';
    }
    if (typeof saveAs === 'undefined') {
        console.warn('FileSaver library not loaded');
    }
    
    pdForm = new PDReportForm();
});

// Handle page unload warning
window.addEventListener('beforeunload', function(e) {
    const form = document.getElementById('pdForm');
    if (form) {
        const formData = new FormData(form);
        let hasData = false;
        
        for (let [key, value] of formData.entries()) {
            if (value.trim() !== '') {
                hasData = true;
                break;
            }
        }
        
        if (hasData) {
            e.preventDefault();
            e.returnValue = 'You have unsaved changes. Are you sure you want to leave?';
            return e.returnValue;
        }
    }
});