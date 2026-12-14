import path from 'path';
import {
    SoapRequestPage,
    RULES as PAN_RULES,
    TEMPLATE_DIR,
    loadSoapTestData,
    validateResponse as validateSoapResponse,
    writeResultToExcel,
} from '../MCA_PAN/MCAPAN.js';

// The TAN flow uses the same SOAP tester front end, Excel handling, XML mapping and
// request/response logging as MCA PAN. Only the settings below are TAN-specific.

// ==========================================
//   TAN SETTINGS
// ==========================================

// Folder where TAN request/response .txt files are written
export const TAN_LOG_DIR = path.join(process.cwd(), 'MCATANlogs');

// TAN templates live in the same folder as the PAN ones
export const TAN_TEMPLATE_DIR = TEMPLATE_DIR;
export const TAN_DEFAULT_TEMPLATE = 'TanRequestTemplate.xml';

// Test data workbook
export const TAN_EXCEL_PATH = path.join(process.cwd(), 'testdata', 'MCA_TAN.xlsx');

// Response validation rules for TAN.
// Same as PAN for now (no SOAP Fault, no errorResponse, <DocumentName> present).
// If the TAN response returns a different success tag (e.g. a TAN or
// acknowledgement number), add it to documentNameTags.
export const TAN_RULES = {
    ...PAN_RULES,
    documentNameTags: ['DocumentName'],
};

// Short Excel headers -> full parent/child path.
// In the TAN request only <name> repeats (applicant <name> block and
// verificationSign/name); use the full path "verificationSign/name" as the header.
// Every other TAN tag is unique, so its plain tag name works as the header.
export const TAN_COLUMN_ALIASES = {};

// ==========================================
//   PAGE OBJECT
// ==========================================

export class TanRequestPage extends SoapRequestPage {
    constructor(page) {
        super(page, {
            logDir: TAN_LOG_DIR,
            templateDir: TAN_TEMPLATE_DIR,
            defaultTemplate: TAN_DEFAULT_TEMPLATE,
            aliases: TAN_COLUMN_ALIASES,
            rules: TAN_RULES,
        });
    }
}

/** Validates a TAN response with the TAN rules. */
export function validateTanResponse(responseXml) {
    return validateSoapResponse(responseXml, TAN_RULES);
}

export { loadSoapTestData, writeResultToExcel };
