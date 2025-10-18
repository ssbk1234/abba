// Copyright (c) 2024 - Excel Upload functionality for ABBA

var ExcelUpload = (function($, XLSX) {
    'use strict';

    function ExcelUploadHandler() {
        this.fileInput = null;
        this.uploadButton = null;
        this.statusElement = null;
        this.inputsView = null;
    }

    ExcelUploadHandler.prototype = {
        init: function(inputsView) {
            this.inputsView = inputsView;
            this.fileInput = document.getElementById('excel-file-input');
            this.uploadButton = document.getElementById('upload-button');
            this.statusElement = document.querySelector('.upload-status');

            this.bindEvents();
        },

        bindEvents: function() {
            var self = this;
            
            // Enable upload button when file is selected
            this.fileInput.addEventListener('change', function(event) {
                var file = event.target.files[0];
                if (file) {
                    self.uploadButton.disabled = false;
                    self.setStatus('File selected: ' + file.name, '');
                } else {
                    self.uploadButton.disabled = true;
                    self.setStatus('', '');
                }
            });

            // Handle upload button click
            this.uploadButton.addEventListener('click', function() {
                self.processExcelFile();
            });
        },

        setStatus: function(message, className) {
            this.statusElement.textContent = message;
            this.statusElement.className = 'upload-status ' + (className || '');
        },

        processExcelFile: function() {
            var file = this.fileInput.files[0];
            if (!file) {
                this.setStatus('Please select a file first', 'error');
                return;
            }

            this.setStatus('Processing file...', '');
            
            var self = this;
            var reader = new FileReader();
            
            reader.onload = function(e) {
                try {
                    var data = new Uint8Array(e.target.result);
                    var workbook = XLSX.read(data, { type: 'array' });
                    
                    // Use the first worksheet
                    var firstSheetName = workbook.SheetNames[0];
                    var worksheet = workbook.Sheets[firstSheetName];
                    
                    // Convert to JSON
                    var jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                    
                    self.parseAndPopulateData(jsonData);
                } catch (error) {
                    console.error('Error processing Excel file:', error);
                    self.setStatus('Error processing file: ' + error.message, 'error');
                }
            };

            reader.onerror = function() {
                self.setStatus('Error reading file', 'error');
            };

            reader.readAsArrayBuffer(file);
        },

        parseAndPopulateData: function(jsonData) {
            if (!jsonData || jsonData.length < 2) {
                this.setStatus('File must contain at least a header row and one data row', 'error');
                return;
            }

            try {
                var headers = jsonData[0];
                var dataRows = jsonData.slice(1);

                // Find column indices
                var columnIndices = this.findColumnIndices(headers);
                if (!columnIndices.isValid) {
                    this.setStatus('Required columns not found. Expected: Label, Successes, Trials', 'error');
                    return;
                }

                // Parse data rows
                var parsedData = this.parseDataRows(dataRows, columnIndices);
                if (parsedData.length === 0) {
                    this.setStatus('No valid data rows found', 'error');
                    return;
                }

                // Populate the form
                this.populateForm(parsedData);
                this.setStatus('Successfully loaded ' + parsedData.length + ' groups from Excel', 'success');
                
            } catch (error) {
                console.error('Error parsing Excel data:', error);
                this.setStatus('Error parsing data: ' + error.message, 'error');
            }
        },

        findColumnIndices: function(headers) {
            var indices = {
                label: -1,
                successes: -1,
                trials: -1,
                isValid: false
            };

            // Normalize headers and find matches
            for (var i = 0; i < headers.length; i++) {
                var header = (headers[i] || '').toString().toLowerCase().trim();
                
                if (header.includes('label') || header.includes('name') || header.includes('group')) {
                    indices.label = i;
                } else if (header.includes('success') || header.includes('conversion')) {
                    indices.successes = i;
                } else if (header.includes('trial') || header.includes('sample') || header.includes('total')) {
                    indices.trials = i;
                }
            }

            indices.isValid = indices.label >= 0 && indices.successes >= 0 && indices.trials >= 0;
            return indices;
        },

        parseDataRows: function(dataRows, columnIndices) {
            var parsedData = [];

            for (var i = 0; i < dataRows.length; i++) {
                var row = dataRows[i];
                
                // Skip empty rows
                if (!row || row.length === 0 || !row[columnIndices.label]) {
                    continue;
                }

                var label = (row[columnIndices.label] || '').toString().trim();
                var successes = this.parseNumber(row[columnIndices.successes]);
                var trials = this.parseNumber(row[columnIndices.trials]);

                // Validate data
                if (label && !isNaN(successes) && !isNaN(trials) && successes >= 0 && trials > 0 && successes <= trials) {
                    parsedData.push({
                        label: label,
                        numSuccesses: successes,
                        numSamples: trials
                    });
                } else {
                    console.warn('Skipping invalid row:', row);
                }
            }

            return parsedData;
        },

        parseNumber: function(value) {
            if (value === null || value === undefined || value === '') {
                return NaN;
            }
            
            // Handle string numbers with commas
            var cleanValue = value.toString().replace(/,/g, '');
            return parseInt(cleanValue, 10);
        },

        populateForm: function(data) {
            if (data.length === 0) {
                return;
            }

            // Use the first row as baseline, rest as variations
            var baseline = data[0];
            var variations = data.slice(1);

            // Set the data using the InputsView
            this.inputsView.setInputs({
                baseline: baseline,
                variations: variations
            });
        }
    };

    return {
        ExcelUploadHandler: ExcelUploadHandler
    };

})(jQuery, XLSX);