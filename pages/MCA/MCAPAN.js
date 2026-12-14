import { expect } from '@playwright/test';
import * as XLSXModule from 'xlsx';
import fs from 'fs';
import path from 'path';
import crypto from 'crypto';
import { config } from '../../config/config.js';

// Under native Node ESM the full SheetJS API (readFile etc.) is only on `default`
const XLSX = typeof XLSXModule.readFile === 'function' ? XLSXModule : XLSXModule.default;

// ==========================================
//   SETTINGS – adjust to your application
// ==========================================

// URL of the SOAP tester front end, from config/.env (checked in navigate()).
export const SOAP_UI_URL = process.env.SOAP_UI_URL;

// Folder where request/response .txt files are written
export const SOAP_LOG_DIR = path.join(process.cwd(), 'test-results', 'MCA', 'MCAlogs');

// Folder holding the XML request templates
export const TEMPLATE_DIR = path.join(process.cwd(), 'testdata', 'MCA', 'soap_templates');
export const DEFAULT_TEMPLATE = 'SoapRequestTemplate.xml';


// Response validation rules (PAN defaults; other flows such as TAN pass their own)
export const RULES = {
    // Tag carrying the document name of a successful response (namespace prefix ignored)
    documentNameTags: ['DocumentName'],
    // Optional extra check: a status tag and the values that mean success.
    // Leave statusTag as null to rely on "no SOAP Fault + document name present".
    statusTag: null,                 // e.g. 'Status' or 'ResponseCode'
    successValues: [],               // e.g. ['SUCCESS', '00']
    responseTimeoutMs: 60_000,
};

// Excel columns that drive the front end / reporting and are NOT request tags
export const CONTROL_COLUMNS = new Set([
    'rowNumber', 'run', 'TC_ID', 'TC_Description',
    'SourceAppID', 'DestAppID', 'TraceID', 'Message', 'RequestTemplate',
    'Document_Name', 'Execution_Status', 'Remarks', 'Executed_On', 'Log_File', 'Used_TraceID',
]);

// Short Excel headers for tags that repeat in the request -> the full parent/child path.
// The same tags also exist under communication-address and assessee-address; to fill
// those, use the full path as the header, e.g. communication-address/pin-code.
export const COLUMN_ALIASES = {
    'flat-door-building':       'office-address/flat-door-building',
    'road-street-block-sector': 'office-address/road-street-block-sector',
    'post-office':              'office-address/post-office',
    'area-locality':            'office-address/area-locality',
    'district':                 'office-address/district',
    'country-region':           'office-address/country-region',
    'state':                    'office-address/state',
    'pin-code':                 'office-address/pin-code',
    'zip':                      'office-address/zip',
};

// Columns written back to Excel after each test
export const RESULT_COLUMNS = ['Document_Name', 'Execution_Status', 'Remarks', 'Executed_On', 'Log_File'];

// ==========================================
//   XML HELPERS
// ==========================================

const escapeXml = (v) => String(v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');

const unescapeXml = (v) => String(v)
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&');

const escapeRegex = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * Finds every element named `tag` (with or without a namespace prefix) between
 * xml[from] and xml[to], including elements nested inside each other.
 */
function findElements(xml, tag, from, to) {
    const re = new RegExp(
        `<((?:[\\w.-]+:)?${escapeRegex(tag)})(\\s[^>]*?)?(?:/>|>([\\s\\S]*?)</\\1\\s*>)`, 'g');
    const scope = xml.slice(from, to);
    const found = [];
    let m;
    while ((m = re.exec(scope)) !== null) {
        const start = from + m.index;
        const attrs = m[2] || '';
        const selfClosing = m[3] === undefined;
        const innerStart = start + 1 + m[1].length + attrs.length + 1; // after "<name attrs>"
        found.push({
            start,
            end: start + m[0].length,
            name: m[1],
            attrs,
            innerStart: selfClosing ? start : innerStart,
            innerEnd: selfClosing ? start : innerStart + m[3].length,
        });
        re.lastIndex = m.index + 1; // keep searching inside this element too
    }
    return found;
}

/**
 * Builds the request XML from a template and one Excel row.
 *
 * Mapping rules for each non-control column with a non-empty value:
 *  - {{Column}} placeholders in the template are replaced.
 *  - "tag" sets the single element with that name, e.g. pancard-name, ns2:cin_number.
 *  - "parent/child" narrows by parent when a tag name repeats,
 *    e.g. applicant-name/lastName, office-address/door-number.
 *  - "tag[2]" picks the 2nd occurrence; usable on any path segment.
 * Columns that match no tag are reported as unmapped; columns that match more than
 * one tag are reported as ambiguous instead of guessing which one was meant; columns
 * that point to a parent tag (e.g. office-address) are reported as containers.
 * Empty cells keep the template's default value.
 * `aliases` maps short Excel headers to full paths (defaults to the PAN aliases).
 */
export function buildRequestXml(template, data, aliases = COLUMN_ALIASES) {
    let xml = template;
    const unmapped = [];
    const ambiguous = [];
    const containers = [];

    for (const [column, rawValue] of Object.entries(data)) {
        if (CONTROL_COLUMNS.has(column) || rawValue === '' || rawValue == null) continue;
        const value = escapeXml(rawValue);

        const placeholder = `{{${column}}}`;
        if (xml.includes(placeholder)) {
            xml = xml.split(placeholder).join(value);
            continue;
        }

        let from = 0;
        let to = xml.length;
        let target = null;
        let problem = null;
        const tagPath = aliases[column] || column;
        const segments = tagPath.split('/').map((s) => s.trim()).filter(Boolean);

        for (const segment of segments) {
            const m = segment.match(/^(.+?)\[(\d+)\]$/);
            const matches = findElements(xml, m ? m[1] : segment, from, to);
            if (m) {
                target = matches[Number(m[2]) - 1];
                if (!target) { problem = 'unmapped'; break; }
            } else if (matches.length === 1) {
                target = matches[0];
            } else {
                problem = matches.length === 0 ? 'unmapped' : 'ambiguous';
                break;
            }
            from = target.innerStart;
            to = target.innerEnd;
        }

        if (problem === 'unmapped') { unmapped.push(column); continue; }
        if (problem === 'ambiguous') { ambiguous.push(column); continue; }

        // Never overwrite a parent tag: that would delete all of its child tags
        if (/<[\w.:-]+[\s/>]/.test(xml.slice(target.innerStart, target.innerEnd))) {
            containers.push(column);
            continue;
        }

        xml = xml.slice(0, target.start)
            + `<${target.name}${target.attrs}>${value}</${target.name}>`
            + xml.slice(target.end);
    }
    return { xml, unmapped, ambiguous, containers };
}

/**
 * Indents XML (one element per line, leaf elements kept on one line) for readable logs.
 * Used only for the .txt files: the request sent to the server is never reformatted.
 * Falls back to the original text if it does not look like XML.
 */
export function prettyXml(xml, indent = '    ') {
    const src = String(xml || '').trim();
    if (!src.startsWith('<')) return src;
    try {
        const tokens = src.replace(/>\s+</g, '><')
            .split(/(<[^>]+>)/)
            .filter((t) => t.trim() !== '')
            .map((t) => (t.startsWith('<') ? t.replace(/\s+/g, ' ').replace(/\s+(\/?>)$/, '$1') : t));

        const lines = [];
        let depth = 0;
        for (let i = 0; i < tokens.length; i++) {
            const t = tokens[i];
            const pad = indent.repeat(Math.max(depth, 0));
            const isTag = t.startsWith('<');
            const isClose = isTag && t.startsWith('</');
            const isSpecial = isTag && /^<[?!]/.test(t);
            const isSelfClosing = isTag && t.endsWith('/>');

            if (isClose) {
                depth--;
                lines.push(indent.repeat(Math.max(depth, 0)) + t);
            } else if (isTag && !isSpecial && !isSelfClosing) {
                // <tag>text</tag> stays on one line
                if (tokens[i + 1] !== undefined && !tokens[i + 1].startsWith('<')
                    && tokens[i + 2] !== undefined && tokens[i + 2].startsWith('</')) {
                    lines.push(pad + t + tokens[i + 1].trim() + tokens[i + 2]);
                    i += 2;
                } else {
                    lines.push(pad + t);
                    depth++;
                }
            } else {
                lines.push(pad + t.trim());
            }
        }
        return lines.join('\r\n');
    } catch {
        return src;
    }
}

/** Text of the first element whose name is in tagNames (namespace prefix and case ignored). */
export function getTagValue(xml, tagNames) {
    for (const t of tagNames) {
        const re = new RegExp(`<((?:[\\w.-]+:)?${escapeRegex(t)})(?:\\s[^>]*)?>([\\s\\S]*?)</\\1\\s*>`, 'i');
        const m = xml.match(re);
        if (m && m[2].trim()) return unescapeXml(m[2].trim());
    }
    return '';
}

/** Returns { success, documentName, reason } for a response XML. `rules` defaults to the PAN RULES. */
export function validateResponse(responseXml, rules = RULES) {
    // Response shown in a <div>/<pre> may come back HTML-escaped
    const xml = responseXml.includes('&lt;') && !responseXml.includes('<') ? unescapeXml(responseXml) : responseXml;

    if (!xml.trim()) return { success: false, documentName: '', reason: 'Empty response' };

    if (/<(?:[\w.-]+:)?Fault\b/i.test(xml)) {
        const fault = getTagValue(xml, ['faultstring', 'Text', 'Reason']) || 'SOAP Fault returned';
        return { success: false, documentName: '', reason: `SOAP Fault: ${fault}` };
    }

    // MCA response: validation errors come back inside <errorResponse> as one or more <errorDesc>
    if (/<(?:[\w.-]+:)?errorResponse\b/i.test(xml)) {
        const descs = [...xml.matchAll(/<((?:[\w.-]+:)?errorDesc)(?:\s[^>]*)?>([\s\S]*?)<\/\1\s*>/gi)]
            .map((m) => unescapeXml(m[2]).replace(/\s+/g, ' ').trim()).filter(Boolean);
        return { success: false, documentName: '', reason: `Error response: ${descs.join(' | ') || 'errorResponse returned'}` };
    }

    if (rules.statusTag) {
        const status = getTagValue(xml, [rules.statusTag]);
        const ok = rules.successValues.map((v) => v.toUpperCase()).includes(status.toUpperCase());
        if (!ok) return { success: false, documentName: '', reason: `${rules.statusTag} = "${status}"` };
    }

    const documentName = getTagValue(xml, rules.documentNameTags);
    if (!documentName) return { success: false, documentName: '', reason: 'Document name not found in response' };

    return { success: true, documentName, reason: 'Successful response' };
}

// ==========================================
//   EXCEL HELPERS
// ==========================================

/** Reads rows with run = yes, keeping the Excel row number. */
export function loadSoapTestData(excelPath) {
    const wb = XLSX.readFile(excelPath);
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    const headers = rows[0].map((h) => String(h).trim());

    return rows.slice(1)
        .map((row, idx) => {
            const data = {};
            headers.forEach((h, i) => { if (h) data[h] = row[i] !== undefined ? String(row[i]).trim() : ''; });
            return { rowNumber: idx + 2, ...data };
        })
        .filter((d) => (d.run || '').toLowerCase() === 'yes');
}

/**
 * Writes result values into the given Excel row. Re-reads the file first so that
 * results of earlier tests are kept; adds missing result columns to the header.
 * Note: the xlsx (SheetJS community) library does not keep cell formatting.
 */
export async function writeResultToExcel(excelPath, rowNumber, results) {
    for (let attempt = 1; attempt <= 3; attempt++) {
        try {
            const wb = XLSX.readFile(excelPath);
            const ws = wb.Sheets[wb.SheetNames[0]];
            const headers = (XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' })[0] || [])
                .map((h) => String(h).trim());

            for (const [column, value] of Object.entries(results)) {
                let col = headers.indexOf(column);
                if (col === -1) {
                    col = headers.length;
                    headers.push(column);
                    XLSX.utils.sheet_add_aoa(ws, [[column]], { origin: { r: 0, c: col } });
                }
                XLSX.utils.sheet_add_aoa(ws, [[value]], { origin: { r: rowNumber - 1, c: col } });
            }
            XLSX.writeFile(wb, excelPath);
            return;
        } catch (err) {
            if (attempt === 3) {
                console.warn(`Could not update Excel row ${rowNumber} (is the file open in Excel?): ${err.message}`);
                return;
            }
            await new Promise((r) => setTimeout(r, 2000));
        }
    }
}

// ==========================================
//   PAGE OBJECT
// ==========================================
//Comment
export class SoapRequestPage {
    /**
     * `options` lets another flow (e.g. TAN) reuse this page object with its own
     * templates, aliases, rules and log folder. Every option defaults to the PAN value.
     */
    constructor(page, options = {}) {
        this.page = page;
        this.logDir = options.logDir || SOAP_LOG_DIR;
        this.templateDir = options.templateDir || TEMPLATE_DIR;
        this.defaultTemplate = options.defaultTemplate || DEFAULT_TEMPLATE;
        this.aliases = options.aliases || COLUMN_ALIASES;
        this.rules = options.rules || RULES;

        this.SourceAppId = page.locator('#sourceAppId');
        this.DestAppId = page.locator('#destAppId');
        this.TraceId = page.locator('#traceId');
        this.MessageSubject = page.locator('#msgSubject');
        this.XMLRequestBody = page.locator('#xmlReqBody');
        this.XMLResponse = page.locator('#xmlResponse');
        this.ResetButton = page.locator('#resetForm');
        this.SubmitButton = page.locator('#submitFormLogin');
    }

    async navigate() {
        // Throws a clear error when SOAP_UI_URL is missing from config/.env
        await this.page.goto(config.soapUiURL);
    }

    /** Builds the request XML for one Excel row and returns it with the resolved TraceID. */
    prepareRequest(data) {
        const templateFile = path.join(this.templateDir, data.RequestTemplate || this.defaultTemplate);
        if (!fs.existsSync(templateFile)) throw new Error(`Request template not found: ${templateFile}`);

        const { xml, unmapped, ambiguous, containers } =
            buildRequestXml(fs.readFileSync(templateFile, 'utf8'), data, this.aliases);
        if (containers.length) {
            throw new Error(`Column(s) point to a parent tag, map its child tags instead: ${containers.join(', ')}`);
        }
        if (ambiguous.length) {
            throw new Error(`Column(s) match more than one tag, use parent/child or [n]: ${ambiguous.join(', ')}`);
        }
        if (unmapped.length) {
            throw new Error(`Column(s) match no tag in ${path.basename(templateFile)}: ${unmapped.join(', ')}`);
        }
        // Blank TraceID -> new UUID on every run (the server rejects a reused correlation id)
        const traceId = data.TraceID || crypto.randomUUID();
        return { requestXml: xml, traceId };
    }

    /** Reads the response box whether it is a textarea/input or a div/pre. */
    async getResponseText() {
        return this.XMLResponse.evaluate((el) => ('value' in el ? el.value : el.textContent) || '');
    }

    /** Resets the form, fills it, submits and waits for a new response. Returns the response XML. */
    async sendRequest(data, requestXml, traceId) {
        // Clear the previous request/response so an old response is never read as the new one
        if (await this.ResetButton.isVisible()) await this.ResetButton.click();

        await this.SourceAppId.fill(data.SourceAppID || '');
        await this.DestAppId.fill(data.DestAppID || '');
        await this.TraceId.fill(traceId);
        await this.MessageSubject.fill(data.Message || '');
        await this.XMLRequestBody.fill(requestXml);

        const before = await this.getResponseText();
        await this.SubmitButton.click();

        await expect.poll(async () => {
            const now = (await this.getResponseText()).trim();
            return now !== '' && now !== before.trim();
        }, { message: 'Waiting for SOAP response', timeout: this.rules.responseTimeoutMs }).toBe(true);

        return (await this.getResponseText()).trim();
    }

    /** Saves request and response into one .txt file and returns its path. */
    saveRequestResponse(data, traceId, requestXml, responseXml, verdict) {
        fs.mkdirSync(this.logDir, { recursive: true });
        const stamp = new Date().toISOString().replace(/[:.]/g, '-');
        const name = `${data.TC_ID || `Row${data.rowNumber}`}_${stamp}.txt`.replace(/[\\/:*?"<>|]/g, '_');
        const file = path.join(this.logDir, name);

        const content = [
            `TC_ID          : ${data.TC_ID || ''}`,
            `Excel Row      : ${data.rowNumber}`,
            `Executed On    : ${new Date().toLocaleString()}`,
            `Source App ID  : ${data.SourceAppID || ''}`,
            `Dest App ID    : ${data.DestAppID || ''}`,
            `Trace ID       : ${traceId}`,
            `Message        : ${data.Message || ''}`,
            `Result         : ${verdict.success ? 'PASS' : 'FAIL'} - ${verdict.reason}`,
            `Document Name  : ${verdict.documentName || ''}`,
            '',
            '==================== REQUEST ====================',
            prettyXml(requestXml),
            '',
            '==================== RESPONSE ===================',
            prettyXml(responseXml),
            '',
        ].join('\r\n');

        fs.writeFileSync(file, content, 'utf8');
        return file;
    }
}
