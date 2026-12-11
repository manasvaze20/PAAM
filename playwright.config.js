import { defineConfig, devices } from '@playwright/test';

const config = ({
testDir: './tests',
timeout : 30*60*1000, // 30 minutes to allow full dry-run of 672 rows
expect : {
timeout: 40*1000,
},
reporter : 'html',
 use: {

  browserName : 'chromium'
 },
 use: {
    // Other shared options (e.g., baseURL, headless, viewport)...
    baseURL: 'https://172.19.75.158/paam/endUserRegisterContact.html', // Example baseURL
    ignoreHTTPSErrors: true, // This ignores HTTPS errors during navigation
    // Trace configuration, etc.
    trace: 'off',
    screenshots:'on',
    video:'off',

  },


});
module.exports = config

