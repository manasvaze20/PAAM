const { chromium } = require('@playwright/test');

(async () => {
  const browser = await chromium.launch({ headless: false });
  const page = await browser.newPage();
  await page.goto('https://172.19.75.158/paam/endUserRegisterContact.html', { ignoreHTTPSErrors: true });
  await page.waitForTimeout(2000);

  // Fill minimum required fields on contact form
  await page.selectOption('#type', { label: 'New PAN - Indian Citizen (Form 49A)' }).catch(() => {});
  await page.selectOption('#cat_applicant1', 'ASSOCIATION OF PERSONS').catch(() => {});
  await page.fill('#l_name_end', 'VAZE').catch(() => {});
  await page.fill('#date_of_birth_reg', '08/02/1993').catch(() => {});
  await page.keyboard.press('Tab');
  await page.fill('#email_id2', 'test@test.com').catch(() => {});
  await page.fill('#rvContactNo', '8097548687').catch(() => {});
  await page.check('#consent').catch(() => {});
  await page.click('#submitForm').catch(() => {});
  await page.waitForTimeout(3000);

  // Handle token page
  await page.click('#NewToken').catch(() => {});
  await page.waitForTimeout(2000);
  await page.click('#submitForm').catch(() => {});
  await page.waitForTimeout(3000);

  // Navigate to Contact & other details tab
  await page.locator('span', { hasText: 'Contact & other details' }).click({ timeout: 10000 }).catch(() => {});
  await page.waitForTimeout(1000);
  await page.check('#no_income').catch(() => {});
  await page.check('#add_comm_ca').catch(() => {});
  await page.waitForTimeout(500);

  // Fill STD code
  const stdSelectors = ['[id="Area_STD Code"]', '#tel_num_stdcode', 'input[name="rvStdCode"]', '#area_std_code', '#Area_STDCode'];
  for (const sel of stdSelectors) {
    try {
      const el = await page.$(sel);
      if (el) {
        await page.fill(sel, '240');
        await page.keyboard.press('Tab');
        await page.waitForTimeout(300);
        console.log('STD filled with selector:', sel);
        break;
      }
    } catch (_) {}
  }

  // Check if #tel_num is present
  const telField = await page.$('#tel_num');
  if (!telField) {
    console.log('❌ #tel_num field NOT found on page');
    await browser.close();
    return;
  }

  console.log('✅ #tel_num found — filling with ABCDEFGHIJ');

  // Register native dialog handler
  page.on('dialog', async (d) => {
    console.log('🚨 NATIVE DIALOG captured:', d.message());
    await d.accept();
  });

  await page.fill('#tel_num', 'ABCDEFGHIJ');
  await page.keyboard.press('Tab');
  await page.waitForTimeout(2000);

  // Scan DOM for visible error elements
  const errorElements = await page.evaluate(() => {
    const selectors = [
      '[class*="alert"]', '[class*="error"]', '[class*="tooltip"]',
      '[class*="modal"]', '[class*="popup"]', '[class*="message"]',
      '[role="alert"]', '[role="dialog"]',
      '#error_msg', '.notif', '.notification',
      '.bootbox', '.swal', '.sweet-alert',
      'span[style*="color:red"]', 'span[style*="color: red"]',
      'p[style*="color"]', 'div[style*="color:red"]',
      '#landline_error', '#tel_num_error', '[id*="tel"][id*="error"]',
      '[id*="landline"]', '.help-block', '.invalid-feedback'
    ];
    const found = [];
    for (const sel of selectors) {
      try {
        const nodes = Array.from(document.querySelectorAll(sel));
        for (const n of nodes) {
          const style = window.getComputedStyle(n);
          if (style.display === 'none' || style.visibility === 'hidden') continue;
          const text = (n.innerText || n.textContent || '').trim();
          if (text && text.length > 1) {
            found.push({ sel, tag: n.tagName, id: n.id, cls: n.className.substring(0, 80), text: text.substring(0, 120) });
          }
        }
      } catch (_) {}
    }
    return found;
  });

  if (errorElements.length) {
    console.log('\n🔍 Visible error/alert elements after Tab:');
    errorElements.forEach(e => console.log(JSON.stringify(e)));
  } else {
    console.log('\n⚠️ No visible error elements found with standard selectors');
  }

  // Dump all visible text near #tel_num
  const surroundingHtml = await page.evaluate(() => {
    const el = document.querySelector('#tel_num');
    if (!el) return 'NOT FOUND';
    const parent = el.closest('.form-group, .row, .col, div') || el.parentElement;
    return parent ? parent.outerHTML.substring(0, 800) : 'no parent';
  });
  console.log('\n📄 HTML around #tel_num:\n', surroundingHtml);

  await page.waitForTimeout(3000);
  await browser.close();
})().catch(e => console.error('Script error:', e));
