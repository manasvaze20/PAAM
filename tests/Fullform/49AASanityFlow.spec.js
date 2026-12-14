import { test, expect } from '@playwright/test';
import * as XLSX from 'xlsx';
import path from 'path';
import fs from 'fs'; // Node.js File System module
import { PANForeign } from '../../pages/Fullform/49AASanityFlow.js';
import { config } from '../../config/Fullform/config.js';

// ==========================================
//   DEFINE SINGLE SCREENSHOTS FOLDER 
// ==========================================
// This creates a folder named 'AllScreenshots' in the root of your project

const SCREENSHOTS_DIR = path.join(process.cwd(), 'AllScreenshots');

// ==========================================
// 1. LOAD TEST DATA SYNCHRONOUSLY
// ==========================================
const excelPath = path.join(process.cwd(), 'testdata', 'Fullform', 'PAN_49AA_Testdata_1.0.xlsx');
const workbook = XLSX.readFile(excelPath);
const sheetName = workbook.SheetNames[0];
const worksheet = workbook.Sheets[sheetName];
const rawData = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: '' });
const headers = rawData[0];

const allTestData = rawData.slice(1)
  .map((row, idx) => {
    const data = {};
    headers.forEach((h, i) => data[String(h).trim()] = row[i] !== undefined ? String(row[i]).trim() : '');
    return { rowNumber: idx + 2, ...data };
  })
  .filter(d => (d.run || '').toLowerCase() === 'yes');

  allTestData.forEach((data) => {
  test(`Positive Create Legal flow Test of row ${data.rowNumber}`, async ({ page }) => {
    const PANForeignIndividualpage = new PANForeign (page);
    await PANForeignIndividualpage.verifyLegalflow(data);
    await PANForeignIndividualpage.captureFullScrollablePage(data);
    await PANForeignIndividualpage.SubmitForm(data);
    await PANForeignIndividualpage.OnBoardedStatusverification(data);

  })
});