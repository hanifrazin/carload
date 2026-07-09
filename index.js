#!/usr/bin/env node

const newman = require('newman');
const ExcelJS = require('exceljs');
const fs = require('fs').promises;
const path = require('path');

class PostmanAuditTrail {
    constructor(collectionPath, environmentPath = null) {
        this.collectionPath = collectionPath;
        this.environmentPath = environmentPath;
        this.auditData = [];
        this.resolvedRequests = new Map();
    }

    /**
     * Sanitize folder name for OS compatibility
     */
    sanitizeFolderName(name) {
        if (!name) return 'unnamed_request';
        
        // Remove illegal characters
        let sanitized = name.replace(/[<>:"/\\|?*]/g, '_');
        
        // Limit length to avoid OS path limits
        const maxLength = 100;
        if (sanitized.length > maxLength) {
            sanitized = sanitized.substring(0, maxLength);
        }
        
        // Remove leading/trailing dots and spaces
        sanitized = sanitized.replace(/^[.\s]+|[.\s]+$/g, '');
        
        return sanitized || 'request';
    }

    /**
     * Generate unique folder name with numbering suffix if needed
     */
    generateUniqueFolderName(baseName, existingNames) {
        let candidate = this.sanitizeFolderName(baseName);
        let counter = 1;
        const originalCandidate = candidate;
        
        while (existingNames.has(candidate)) {
            candidate = `${originalCandidate}_${counter}`;
            counter++;
        }
        
        existingNames.add(candidate);
        return candidate;
    }

    /**
     * Sanitize Excel sheet name (max 31 chars, no illegal chars)
     */
    sanitizeSheetName(name) {
        if (!name) return 'Sheet';
        
        // Remove illegal Excel sheet name characters
        let sanitized = name.replace(/[\\/?*\[\]]/g, '_');
        
        // Limit to 31 characters
        if (sanitized.length > 31) {
            sanitized = sanitized.substring(0, 31);
        }
        
        // Remove leading/trailing single quotes
        sanitized = sanitized.replace(/^'+|'+$/g, '');
        
        // Ensure not empty
        sanitized = sanitized || 'Sheet';
        
        return sanitized;
    }

    /**
     * Generate unique sheet name with numbering suffix if needed
     */
    generateUniqueSheetName(baseName, existingSheets) {
        let candidate = this.sanitizeSheetName(baseName);
        let counter = 1;
        const originalCandidate = candidate;
        
        while (existingSheets.has(candidate)) {
            // Try to preserve as much of original name as possible
            const suffix = `_${counter}`;
            const availableLength = 31 - suffix.length;
            candidate = originalCandidate.substring(0, availableLength) + suffix;
            counter++;
            
            // If we've exhausted naming options, use simple numbering
            if (counter > 10) {
                candidate = `Sheet_${counter}`;
            }
        }
        
        existingSheets.add(candidate);
        return candidate;
    }

    /**
     * Format JSON with pretty printing and apostrophe prefix for Excel
     */
    formatJsonForExcel(jsonString) {
        try {
            const obj = typeof jsonString === 'string' ? JSON.parse(jsonString) : jsonString;
            const prettyJson = JSON.stringify(obj, null, 2);
            return `'${prettyJson}`;
        } catch (e) {
            // If not valid JSON, treat as plain text
            return `'${jsonString}`;
        }
    }

    /**
     * Generate Indonesian date folder name
     */
    getIndonesianDateFolder() {
        const now = new Date();
        const formatter = new Intl.DateTimeFormat('id-ID', {
            weekday: 'long',
            day: '2-digit',
            month: '2-digit',
            year: 'numeric',
            timeZone: 'Asia/Jakarta'
        });
        
        const parts = formatter.formatToParts(now);
        const weekday = parts.find(p => p.type === 'weekday')?.value || '';
        const day = parts.find(p => p.type === 'day')?.value || '';
        const month = parts.find(p => p.type === 'month')?.value || '';
        const year = parts.find(p => p.type === 'year')?.value || '';
        
        return `${weekday}, ${day}-${month}-${year}`;
    }

    /**
     * Create directory structure
     */
    async createDirectoryStructure(requestName, rootDir) {
        const existingFolders = new Set(
            (await fs.readdir(rootDir, { withFileTypes: true }))
                .filter(dirent => dirent.isDirectory())
                .map(dirent => dirent.name)
        );
        
        const folderName = this.generateUniqueFolderName(requestName, existingFolders);
        const requestDir = path.join(rootDir, folderName);
        
        await fs.mkdir(requestDir, { recursive: true });
        return { folderName, requestDir };
    }

    /**
     * Save JSON files for a request
     */
    async saveRequestFiles(requestDir, requestName, data) {
        const safeName = this.sanitizeFolderName(requestName);
        
        // Save header
        const headerFile = path.join(requestDir, `header_${safeName}.json`);
        await fs.writeFile(
            headerFile,
            JSON.stringify(data.headers || {}, null, 2),
            'utf8'
        );
        
        // Save payload
        const payloadFile = path.join(requestDir, `payload_${safeName}.json`);
        await fs.writeFile(
            payloadFile,
            JSON.stringify(data.payload || {}, null, 2),
            'utf8'
        );
        
        // Save response
        const responseFile = path.join(requestDir, `response_${safeName}.json`);
        await fs.writeFile(
            responseFile,
            JSON.stringify(data.response || {}, null, 2),
            'utf8'
        );
    }

    /**
     * Generate Excel report
     */
    async generateExcelReport(rootDir, collectionName, auditData) {
        const workbook = new ExcelJS.Workbook();
        const excelFileName = `result_${this.sanitizeFolderName(collectionName)}.xlsx`;
        const excelPath = path.join(rootDir, excelFileName);
        
        const existingSheets = new Set();
        
        // Create a summary sheet with all requests
        const summarySheet = workbook.addWorksheet('Summary');
        this.setupSummarySheet(summarySheet);
        
        // Populate summary sheet
        auditData.forEach((data, index) => {
            summarySheet.addRow([
                index + 1,
                data.requestName,
                data.baseUrl,
                data.endpoint,
                data.method,
                this.formatJsonForExcel(data.headers),
                this.formatJsonForExcel(data.payload),
                data.responseCode,
                this.formatJsonForExcel(data.response)
            ]);
        });
        
        // Apply styling to summary sheet
        this.applySheetStyling(summarySheet);
        
        // Create individual sheets for each request
        for (const data of auditData) {
            const sheetName = this.generateUniqueSheetName(
                data.requestName,
                existingSheets
            );
            const sheet = workbook.addWorksheet(sheetName);
            this.setupDetailSheet(sheet, data);
        }
        
        // Save workbook
        await workbook.xlsx.writeFile(excelPath);
        console.log(`Excel report generated: ${excelPath}`);
        
        return excelPath;
    }

    /**
     * Setup summary sheet columns
     */
    setupSummarySheet(sheet) {
        sheet.columns = [
            { header: 'No', key: 'no', width: 5 },
            { header: 'Request Name', key: 'requestName', width: 30 },
            { header: 'Base Url', key: 'baseUrl', width: 30 },
            { header: 'API Endpoint', key: 'endpoint', width: 30 },
            { header: 'Method', key: 'method', width: 10 },
            { header: 'Header', key: 'header', width: 40 },
            { header: 'Payload', key: 'payload', width: 40 },
            { header: 'Response Code', key: 'responseCode', width: 15 },
            { header: 'Response', key: 'response', width: 40 }
        ];
        
        // Set header row style
        sheet.getRow(1).font = { bold: true };
        sheet.autoFilter = {
            from: 'A1',
            to: 'I1'
        };
    }

    /**
     * Setup detail sheet for individual request
     */
    setupDetailSheet(sheet, data) {
        sheet.columns = [
            { header: 'Field', key: 'field', width: 20 },
            { header: 'Value', key: 'value', width: 50 }
        ];
        
        const rows = [
            ['Request Name', data.requestName],
            ['Base URL', data.baseUrl],
            ['Endpoint', data.endpoint],
            ['Method', data.method],
            ['Response Code', data.responseCode],
            ['', ''],
            ['Headers', this.formatJsonForExcel(data.headers)],
            ['', ''],
            ['Payload', this.formatJsonForExcel(data.payload)],
            ['', ''],
            ['Response', this.formatJsonForExcel(data.response)]
        ];
        
        rows.forEach(row => sheet.addRow(row));
        
        // Apply styling
        sheet.getRow(1).font = { bold: true };
        
        // Set wrap text for JSON cells
        [7, 9, 11].forEach(rowNum => {
            const cell = sheet.getCell(`B${rowNum}`);
            cell.alignment = { wrapText: true, vertical: 'top' };
        });
    }

    /**
     * Apply styling to sheet
     */
    applySheetStyling(sheet) {
        // Set wrap text for JSON columns
        ['F', 'G', 'I'].forEach(col => {
            for (let row = 2; row <= sheet.rowCount; row++) {
                const cell = sheet.getCell(`${col}${row}`);
                cell.alignment = { wrapText: true, vertical: 'top' };
            }
        });
        
        // Auto-fit columns
        sheet.columns.forEach(column => {
            let maxLength = 0;
            column.eachCell({ includeEmpty: true }, cell => {
                const cellLength = cell.value ? cell.value.toString().length : 0;
                if (cellLength > maxLength) {
                    maxLength = cellLength;
                }
            });
            column.width = Math.min(maxLength + 2, 50);
        });
    }

    /**
     * Inject test script to capture resolved data
     */
    injectTestScript(collection) {
        const testScript = `
            console.log("___RESOLVED_DATA___", JSON.stringify({
                name: pm.info.requestName,
                headers: pm.request.headers.toObject(),
                body: pm.request.body ? pm.request.body.raw : "",
                url: pm.request.url.toString()
            }));
        `;
        
        // Function to recursively inject into all requests
        const injectIntoItem = (item) => {
            if (item.request) {
                // Add test script to existing tests or create new test object
                if (!item.event) {
                    item.event = [];
                }
                
                // Find test event or create one
                let testEvent = item.event.find(e => e.listen === 'test');
                if (!testEvent) {
                    testEvent = {
                        listen: 'test',
                        script: {
                            type: 'text/javascript',
                            exec: []
                        }
                    };
                    item.event.push(testEvent);
                }
                
                // Add our test script
                if (Array.isArray(testEvent.script.exec)) {
                    testEvent.script.exec.push(testScript);
                } else if (typeof testEvent.script.exec === 'string') {
                    testEvent.script.exec = [testEvent.script.exec, testScript];
                } else {
                    testEvent.script.exec = [testScript];
                }
            }
            
            // Recursively process items
            if (item.item && Array.isArray(item.item)) {
                item.item.forEach(injectIntoItem);
            }
        };
        
        injectIntoItem(collection);
        return collection;
    }

    /**
     * Parse console output for resolved data
     */
    parseConsoleOutput(output) {
        const prefix = '___RESOLVED_DATA___';
        if (output.includes(prefix)) {
            try {
                const jsonStr = output.substring(output.indexOf(prefix) + prefix.length).trim();
                return JSON.parse(jsonStr);
            } catch (error) {
                console.error('Error parsing resolved data:', error);
            }
        }
        return null;
    }

    /**
     * Run Newman collection
     */
    async run() {
        try {
            console.log('Starting Postman collection audit...');
            
            // Load collection
            const collectionData = JSON.parse(
                await fs.readFile(this.collectionPath, 'utf8')
            );
            
            // Inject test scripts
            const modifiedCollection = this.injectTestScript(collectionData);
            
            // Create root directory
            const rootDir = this.getIndonesianDateFolder();
            await fs.mkdir(rootDir, { recursive: true });
            console.log(`Created audit directory: ${rootDir}`);
            
            // Track current request being executed
            let currentRequestName = null;
            
            // Run Newman
            await new Promise((resolve, reject) => {
                newman.run({
                    collection: modifiedCollection,
                    environment: this.environmentPath ? require(this.environmentPath) : undefined,
                    reporters: 'cli',
                    timeout: 30000
                }, (err, summary) => {
                    if (err) {
                        reject(err);
                        return;
                    }
                    
                    // Process summary
                    this.processNewmanSummary(summary);
                    resolve();
                })
                .on('console', (output) => {
                    const resolvedData = this.parseConsoleOutput(output.messages[0]);
                    if (resolvedData) {
                        this.resolvedRequests.set(resolvedData.name, {
                            headers: resolvedData.headers,
                            payload: resolvedData.body,
                            url: resolvedData.url
                        });
                        currentRequestName = resolvedData.name;
                    }
                })
                .on('request', (error, execution) => {
                    if (error) {
                        console.error('Request error:', error);
                    }
                    
                    if (execution && currentRequestName) {
                        // Store request data for later processing
                        const resolvedData = this.resolvedRequests.get(currentRequestName) || {};
                        
                        this.auditData.push({
                            requestName: currentRequestName,
                            baseUrl: execution.request.url.protocol ? 
                                `${execution.request.url.protocol}//${execution.request.url.host.join('.')}` : 
                                '',
                            endpoint: execution.request.url.path ? 
                                execution.request.url.path.join('/') : '',
                            method: execution.request.method,
                            headers: resolvedData.headers || {},
                            payload: resolvedData.payload || '',
                            responseCode: execution.response ? execution.response.code : 0,
                            response: execution.response ? execution.response.stream.toString() : ''
                        });
                    }
                });
            });
            
            // Create directories and save files
            const folderPromises = this.auditData.map(async (data) => {
                const { requestDir } = await this.createDirectoryStructure(data.requestName, rootDir);
                
                await this.saveRequestFiles(requestDir, data.requestName, {
                    headers: data.headers,
                    payload: data.payload,
                    response: data.response
                });
                
                console.log(`Saved files for: ${data.requestName}`);
            });
            
            await Promise.all(folderPromises);
            
            // Generate Excel report
            const collectionName = path.basename(this.collectionPath, '.json');
            await this.generateExcelReport(rootDir, collectionName, this.auditData);
            
            console.log('\n=== Audit Complete ===');
            console.log(`Total requests processed: ${this.auditData.length}`);
            console.log(`Audit directory: ${path.resolve(rootDir)}`);
            
        } catch (error) {
            console.error('Audit failed:', error);
            process.exit(1);
        }
    }

    /**
     * Process Newman summary for additional data
     */
    processNewmanSummary(summary) {
        if (summary.run && summary.run.executions) {
            summary.run.executions.forEach((execution, index) => {
                if (this.auditData[index]) {
                    // Enhance with additional data from summary if needed
                    const auditItem = this.auditData[index];
                    
                    // Extract URL components if not already set
                    if (!auditItem.baseUrl && execution.request && execution.request.url) {
                        const url = execution.request.url;
                        if (url.protocol && url.host) {
                            auditItem.baseUrl = `${url.protocol}//${url.host.join('.')}`;
                            auditItem.endpoint = url.path ? url.path.join('/') : '';
                        }
                    }
                    
                    // Ensure response code is set
                    if (!auditItem.responseCode && execution.response) {
                        auditItem.responseCode = execution.response.code;
                    }
                }
            });
        }
    }
}

/**
 * CLI entry point
 */
async function main() {
    const args = process.argv.slice(2);
    
    if (args.length < 1 || args.includes('--help') || args.includes('-h')) {
        console.log(`
Postman Collection Audit Trail Generator

Usage:
  node index.js <collection.json> [environment.json]

Arguments:
  collection.json    Path to Postman collection JSON file
  environment.json   (Optional) Path to Postman environment JSON file

Examples:
  node index.js my-collection.json
  node index.js my-collection.json my-environment.json
        `);
        process.exit(0);
    }
    
    const collectionPath = args[0];
    const environmentPath = args[1] || null;
    
    // Validate file existence
    try {
        await fs.access(collectionPath);
        if (environmentPath) {
            await fs.access(environmentPath);
        }
    } catch (error) {
        console.error(`Error: File not found - ${error.path}`);
        process.exit(1);
    }
    
    // Run audit
    const audit = new PostmanAuditTrail(collectionPath, environmentPath);
    await audit.run();
}

// Run if called directly
if (require.main === module) {
    main().catch(error => {
        console.error('Fatal error:', error);
        process.exit(1);
    });
}

module.exports = PostmanAuditTrail;