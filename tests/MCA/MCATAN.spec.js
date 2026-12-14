import { test, expect } from '@playwright/test';
import path from 'path';
import {
    TanRequestPage,
    TAN_EXCEL_PATH,
    loadSoapTestData,
    validateTanResponse,
    writeResultToExcel,
} from '../../pages/MCA/MCATAN.js';

// ==========================================
// 1. LOAD TEST DATA (rows with run = yes)
// ==========================================
const excelPath = TAN_EXCEL_PATH;
const allTestData = loadSoapTestData(excelPath);

// Always run with a visible browser so the execution can be watched
test.use({ headless: false });

// ==========================================
// 2. ONE TEST PER EXCEL ROW
// ==========================================
// Rows run one after another in a single worker so Excel updates never overlap;
// a failed row does not skip the remaining rows.
test.describe('MCA TAN SOAP request flow', () => {
    test.describe.configure({ mode: 'default' });

    // The internal SOAP tester (accessed by IP) serves a certificate issued for a different name
    test.use({ ignoreHTTPSErrors: true });

    allTestData.forEach((data) => {
        test(`TAN request ${data.TC_ID || ''} - Excel row ${data.rowNumber}`, async ({ page }) => {
            const tanPage = new TanRequestPage(page);

            let requestXml = '';
            let responseXml = '';
            let traceId = data.TraceID;
            let verdict = { success: false, documentName: '', reason: '' };
            let logFile = '';

            try {
                await tanPage.navigate();

                ({ requestXml, traceId } = tanPage.prepareRequest(data));
                responseXml = await tanPage.sendRequest(data, requestXml, traceId);

                verdict = validateTanResponse(responseXml);
            } catch (err) {
                verdict = { success: false, documentName: '', reason: `Execution error: ${err.message.split('\n')[0]}` };
            } finally {
                logFile = tanPage.saveRequestResponse(data, traceId, requestXml, responseXml, verdict);

                await writeResultToExcel(excelPath, data.rowNumber, {
                    Document_Name: verdict.documentName,
                    Execution_Status: verdict.success ? 'Pass' : 'Fail',
                    Remarks: verdict.reason,
                    Executed_On: new Date().toLocaleString(),
                    Log_File: path.relative(process.cwd(), logFile),
                    Used_TraceID: traceId,
                });

                await test.info().attach('request-response', { path: logFile, contentType: 'text/plain' });
            }

            expect(verdict.success, verdict.reason).toBe(true);
            expect(verdict.documentName, 'Document name should be extracted from response').not.toBe('');
        });
    });
});
