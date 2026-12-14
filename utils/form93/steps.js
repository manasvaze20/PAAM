// Steps shared by the Form 93 (49A Individual) e-KYC and e-Sign flows (paperlessFlow.js): token, confirmation
// page and test-gateway payment. Copied unchanged from the working physical flow,
// tests/SanityFlows/AckGen-Fullform49AIndividualPhysical.spec.js, which keeps its own copy: a portal change in one of
// these steps has to be fixed in both places.

async function captureTokenNumber(page) {
  try {
    // 1) New confirmation page pattern: Token Number (0000089451)
    //    Usually rendered inside an <h3><b>...</b></h3> block.
    const tokenLocator = page.locator("h3 b", { hasText: "Token Number (" });
    let count = await tokenLocator.count();

    if (count) {
      const text = (await tokenLocator.first().innerText()).trim();
      let match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    // 2) Fallback for any element containing "Token Number (" text
    const fallback = page.locator("text=Token Number (");
    count = await fallback.count();
    if (count) {
      const text = (await fallback.first().innerText()).trim();
      const match = text.match(/Token Number\s*\((\d+)\)/i);
      if (match && match[1]) return match[1];
    }

    // 3) Navbar/login pattern: "Temporary Token number: 0054270175"
    //    This text is inside a <span> in the top bar. We search for any
    //    element containing the phrase and then regex for the digits.
    const tempTokenLocator = page.locator("text=Temporary Token number");
    count = await tempTokenLocator.count();
    if (count) {
      const text = (await tempTokenLocator.first().innerText()).trim();
      const match = text.match(/Temporary Token number[^0-9]*([0-9]+)/i);
      if (match && match[1]) return match[1];
    }

    // 4) Last resort: scan full page text for any known pattern.
    const bodyText = (await page.locator("body").innerText()).trim();
    let match = bodyText.match(/Token Number\s*\((\d+)\)/i);
    if (match && match[1]) return match[1];

    match = bodyText.match(/Temporary Token number[^0-9]*([0-9]+)/i);
    if (match && match[1]) return match[1];

    // Newer confirmation copy: "Your token number [0054271193] has been successfully generated ..."
    match = bodyText.match(/token number[^0-9]*\[(\d+)\]/i);
    if (match && match[1]) return match[1];

    return null;
  } catch (e) {
    console.log(`⚠️ Token capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

async function getBlankMandatoryFields(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    const getLabelText = (element) => {
      const formGroup = element.closest('.form-group, .col-sm-2, .col-sm-3, .col-sm-4, .col-sm-6, .col-md-12, .row');
      if (formGroup) {
        const label = formGroup.querySelector('label, .mainlabel, h5');
        if (label) return (label.textContent || '').replace(/\s+/g, ' ').trim();
      }

      if (element.id) {
        const direct = document.querySelector(`label[for="${element.id}"]`);
        if (direct) return (direct.textContent || '').replace(/\s+/g, ' ').trim();
      }

      return '';
    };

    const requiredCandidates = Array.from(
      document.querySelectorAll('input, select, textarea')
    ).filter((element) => {
      if (!isVisible(element)) return false;
      if (element.disabled || element.readOnly) return false;

      const type = (element.type || '').toLowerCase();
      if (['hidden', 'button', 'submit'].includes(type)) return false;

      const labelText = getLabelText(element);
      const ariaRequired = (element.getAttribute('aria-required') || '').toLowerCase() === 'true';
      const required = element.required || ariaRequired || labelText.includes('*');
      return required;
    });

    const results = [];
    for (const element of requiredCandidates) {
      const tag = element.tagName.toLowerCase();
      const type = (element.type || '').toLowerCase();
      const label = getLabelText(element);
      const id = element.id || element.name || tag;

      if (tag === 'select') {
        const value = (element.value || '').trim();
        const text = ((element.options[element.selectedIndex] || {}).text || '').trim();
        if (!value || /^-+\s*select\s*-+$/i.test(text) || /^select$/i.test(text)) {
          results.push({ id, label, value: text || value || '' });
        }
        continue;
      }

      if (type === 'radio' || type === 'checkbox') {
        const group = element.name
          ? Array.from(document.querySelectorAll(`input[name="${element.name}"]`)).filter(isVisible)
          : [element];
        const anyChecked = group.some((node) => node.checked);
        if (!anyChecked) {
          results.push({ id: element.name || id, label, value: '' });
        }
        continue;
      }

      const value = (element.value || '').trim();
      if (!value) {
        results.push({ id, label, value });
      }
    }

    const unique = [];
    const seen = new Set();
    for (const item of results) {
      const key = `${item.id}|${item.label}`;
      if (!seen.has(key)) {
        seen.add(key);
        unique.push(item);
      }
    }

    return unique;
  });
}

async function hasDemandDraftStepAvailable(page) {
  const selectors = [
    'input[type="radio"][value="01"]',
    '#ddName',
    '#ddDate',
    'a:has-text("OTHER PAYMENT MODES")',
    '#hdfc',
    '#paytm',
    '#pay',
    '#payConfirm',
    '#continuePayment',
    '#submitAadhaarFullForm',
    '#submitPdf',
  ];

  for (const selector of selectors) {
    const count = await page.locator(selector).count().catch(() => 0);
    if (count > 0) return true;
  }

  return /fullFormSubmit\.html|ddSave\.html|generatePdf\.html/i.test(page.url());
}

async function waitForBlockingOverlayToClear(page, timeout = 20000) {
  await page
    .waitForFunction(
      () => {
        const overlays = Array.from(document.querySelectorAll('.loader-mask'));
        if (!overlays.length) return true;

        return overlays.every((overlay) => {
          if (!(overlay instanceof HTMLElement)) return true;
          const style = window.getComputedStyle(overlay);
          const rect = overlay.getBoundingClientRect();
          return (
            style.display === 'none' ||
            style.visibility === 'hidden' ||
            style.pointerEvents === 'none' ||
            Number(style.opacity || '1') === 0 ||
            rect.width === 0 ||
            rect.height === 0
          );
        });
      },
      null,
      { timeout }
    )
    .catch(() => {});
}

async function clickVisibleWithOverlayGuard(targetPage, selectors, timeout = 20000) {
  const selectorList = Array.isArray(selectors) ? selectors : [selectors];

  for (const selector of selectorList) {
    const locator = targetPage.locator(selector).first();
    const count = await locator.count().catch(() => 0);
    if (!count) continue;

    const visible = await locator.isVisible().catch(() => false);
    if (!visible) continue;

    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await locator.scrollIntoViewIfNeeded().catch(() => {});

    try {
      await locator.click({ timeout });
    } catch (error) {
      await waitForBlockingOverlayToClear(targetPage, 5000);
      await locator.evaluate((node) => {
        if (node instanceof HTMLElement) {
          node.click();
        }
      });
    }

    return true;
  }

  return false;
}

// Test-gateway payment (HDFC/Juspay, NetBanking, Axis, CHARGED). Returns the first page after the payment:
// the Aadhaar authentication page. The physical spec goes on from there itself; e-KYC and e-Sign use advanceToOtpPage().
async function payThroughTestGateway(page) {
  const setRadio = async (targetPage, selector, timeout = 20000) => {
    const radio = targetPage.locator(selector).first();
    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await radio.waitFor({ state: 'attached', timeout });
    await targetPage.evaluate((targetSelector) => {
      const element = document.querySelector(targetSelector);
      if (!(element instanceof HTMLInputElement)) return;
      element.disabled = false;
      element.checked = true;
      element.dispatchEvent(new MouseEvent('click', { bubbles: true }));
      element.dispatchEvent(new Event('input', { bubbles: true }));
      element.dispatchEvent(new Event('change', { bubbles: true }));
    }, selector);
    await radio.check({ timeout: 10000 }).catch(() => {});
  };

  const getActivePage = async () => {
    const pages = page.context().pages();
    for (const candidate of [...pages].reverse()) {
      if (!candidate.isClosed()) {
        return candidate;
      }
    }
    return page;
  };

  const waitForEnabled = async (targetPage, selector, timeout = 20000) => {
    await targetPage.waitForFunction(
      (targetSelector) => {
        const element = document.querySelector(targetSelector);
        return !!element && !element.disabled;
      },
      selector,
      { timeout }
    );
  };

  const waitForChildWindow = async (openerPage, triggerAction, timeout = 30000) => {
    const context = openerPage.context();
    const existingPages = new Set(context.pages());

    const popupPromise = openerPage.waitForEvent('popup', { timeout }).catch(() => null);
    const contextPagePromise = context.waitForEvent('page', { timeout }).catch(() => null);

    await triggerAction();

    let childPage = await Promise.race([
      popupPromise,
      contextPagePromise,
      openerPage.waitForTimeout(3000).then(() => null),
    ]);

    if (!childPage) {
      const pagesNow = context.pages().filter((candidate) => !candidate.isClosed());
      childPage = pagesNow.find((candidate) => !existingPages.has(candidate)) || null;
    }

    if (childPage && !childPage.isClosed()) {
      await childPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
      await childPage.waitForTimeout(1200).catch(() => {});
      return childPage;
    }

    return null;
  };

  const selectGatewayStatus = async (targetPage, statusText, timeout = 20000) => {
    const dropdownToggle = targetPage.locator('#txnStateDropdownToggle').first();
    const statusMenu = targetPage.locator('#txnStateDropdownMenu').first();

    if ((await dropdownToggle.count().catch(() => 0)) === 0) {
      return false;
    }

    await waitForBlockingOverlayToClear(targetPage, Math.min(timeout, 15000));
    await dropdownToggle.waitFor({ state: 'visible', timeout });
    await dropdownToggle.click({ timeout }).catch(async () => {
      await dropdownToggle.evaluate((node) => {
        if (node instanceof HTMLElement) {
          node.click();
        }
      });
    });

    await statusMenu.waitFor({ state: 'visible', timeout }).catch(() => {});
    const option = statusMenu.locator('span.item-text').filter({ hasText: statusText }).first();
    if ((await option.count().catch(() => 0)) > 0) {
      await option.click({ timeout }).catch(async () => {
        await option.evaluate((node) => {
          if (node instanceof HTMLElement) {
            node.click();
          }
        });
      });
    } else {
      await targetPage.evaluate((desiredStatus) => {
        const input = document.querySelector('#txnStateInput');
        const text = document.querySelector('#txnStateDropdownText .item-text');
        if (input instanceof HTMLInputElement) {
          input.value = desiredStatus;
          input.dispatchEvent(new Event('input', { bubbles: true }));
          input.dispatchEvent(new Event('change', { bubbles: true }));
        }
        if (text instanceof HTMLElement) {
          text.textContent = desiredStatus;
        }
      }, statusText);
    }

    return true;
  };

  const resolveGatewaySimulatorPage = async (seedPage, timeout = 45000) => {
    const deadline = Date.now() + timeout;

    while (Date.now() < deadline) {
      const openPages = page.context().pages().filter((candidate) => !candidate.isClosed());

      for (const candidate of [...openPages].reverse()) {
        await candidate.waitForLoadState('domcontentloaded', { timeout: 5000 }).catch(() => {});
        const hasDropdown = (await candidate.locator('#txnStateDropdownToggle').count().catch(() => 0)) > 0;
        const hasSubmit = (await candidate.locator('#submitButton').count().catch(() => 0)) > 0;

        if (hasDropdown || hasSubmit) {
          return candidate;
        }

        const goToPaymentLink = candidate.locator('a:has-text("Go To Payment")').first();
        const hasGoToPayment = (await goToPaymentLink.count().catch(() => 0)) > 0;
        if (hasGoToPayment) {
          console.log('ℹ️ HDFC gateway is on Payment in progress; opening simulator via Go To Payment.');
          const simulatorPopup = await waitForChildWindow(
            candidate,
            async () => {
              await clickVisibleWithOverlayGuard(candidate, [
                'a:has-text("Go To Payment")',
                'text="Go To Payment"',
              ], 10000);
            },
            15000
          );

          if (simulatorPopup && !simulatorPopup.isClosed()) {
            await simulatorPopup.bringToFront().catch(() => {});
            await simulatorPopup.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
            const popupHasDropdown = (await simulatorPopup.locator('#txnStateDropdownToggle').count().catch(() => 0)) > 0;
            const popupHasSubmit = (await simulatorPopup.locator('#submitButton').count().catch(() => 0)) > 0;
            if (popupHasDropdown || popupHasSubmit) {
              return simulatorPopup;
            }
          }
        }
      }

      await seedPage.waitForTimeout(1500).catch(() => {});
    }

    return null;
  };

  const waitForPostPaymentReturn = async (targetPage, timeout = 90000) => {
    const deadline = Date.now() + timeout;

    while (Date.now() < deadline) {
      const openPages = page.context().pages().filter((candidate) => !candidate.isClosed());

      for (const candidate of [...openPages].reverse()) {
        await candidate.waitForLoadState('domcontentloaded', { timeout: 5000 }).catch(() => {});
        const candidateUrl = candidate.url();

        if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(candidateUrl)) {
          return candidate;
        }

        if (/hdfcOrderStatusAPIReqRes|pay\/response/i.test(candidateUrl)) {
          const continueButton = candidate.locator('#continuePayment').first();
          const hasContinueButton = (await continueButton.count().catch(() => 0)) > 0;

          if (hasContinueButton) {
            console.log('ℹ️ HDFC payment receipt detected; clicking Continue to return to PAN flow.');

            const returnPopup = await waitForChildWindow(
              candidate,
              async () => {
                await clickVisibleWithOverlayGuard(candidate, [
                  '#continuePayment',
                  'button:has-text("Continue")',
                  'a:has-text("Continue")',
                  'input[type="submit"][value*="Continue"]',
                ], 10000);
              },
              15000
            );

            if (returnPopup && !returnPopup.isClosed()) {
              await returnPopup.bringToFront().catch(() => {});
              await returnPopup.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
              const returnUrl = returnPopup.url();
              if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(returnUrl)) {
                return returnPopup;
              }
            }

            await Promise.race([
              candidate.waitForURL(/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i, {
                timeout: 20000,
              }).catch(() => {}),
              targetPage.waitForTimeout(2500).catch(() => {}),
            ]);

            const refreshedUrl = candidate.url();
            if (/proceedAadhaarDetails\.html|generatePdf\.html|continuePayment|paytmResponseAfterStatus/i.test(refreshedUrl)) {
              return candidate;
            }
          }

          const clicked = await clickVisibleWithOverlayGuard(candidate, [
            '#continuePayment',
            'button:has-text("Continue")',
            'a:has-text("Continue")',
            'input[type="submit"][value*="Continue"]',
            'button:has-text("Proceed")',
            'a:has-text("Proceed")',
            'input[type="submit"][value*="Proceed"]',
            'button:has-text("Next")',
            'a:has-text("Next")',
          ], 5000).catch(() => false);

          if (clicked) {
            await candidate.waitForTimeout(1500).catch(() => {});
          }
        }
      }

      await targetPage.waitForTimeout(1500).catch(() => {});
    }

    return getActivePage();
  };

  const otherPaymentModesLink = page.locator('a:has-text("OTHER PAYMENT MODES")').first();
  if ((await otherPaymentModesLink.count().catch(() => 0)) > 0) {
    await clickVisibleWithOverlayGuard(page, 'a:has-text("OTHER PAYMENT MODES")', 30000);
  }

  await setRadio(page, '#hdfc');
  await setRadio(page, '#agree');
  await waitForEnabled(page, '#pay').catch(() => {});
  await clickVisibleWithOverlayGuard(page, ['#pay', 'button:has-text("Proceed to Payment")'], 30000);

  await Promise.race([
    page.waitForURL(/ddSave\.html|payment|paytm|theia|hdfc/i, { timeout: 15000 }).catch(() => {}),
    page.locator('#payConfirm').first().waitFor({ state: 'visible', timeout: 15000 }).catch(() => {}),
    page.waitForTimeout(2000),
  ]);

  const payConfirmButton = page.locator('#payConfirm').first();
  if ((await payConfirmButton.count().catch(() => 0)) > 0) {
    await waitForEnabled(page, '#payConfirm').catch(() => {});
    const payConfirmPopup = await waitForChildWindow(
      page,
      async () => {
        await clickVisibleWithOverlayGuard(page, ['#payConfirm', 'button:has-text("Pay Confirm")'], 30000);
      },
      45000
    );
    await page.waitForTimeout(1500);

    if (payConfirmPopup) {
      console.log('ℹ️ HDFC payment opened in a child window after Pay Confirm.');
      await payConfirmPopup.bringToFront().catch(() => {});
    }
  }

  let paymentPage = page;
  for (let attempt = 0; attempt < 10; attempt += 1) {
    const candidate = await getActivePage();
    const candidateUrl = candidate.url();
    if (/paytm|theia|mockbank|responseAPIRequest|paytmResponseAfterStatus|smartgateway|payment-page|pay\/start|pay\/response|hdfc/i.test(candidateUrl)) {
      paymentPage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await paymentPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await waitForBlockingOverlayToClear(paymentPage, 10000);
  await paymentPage.waitForTimeout(1500);

  if (/smartgateway|payment-page|pay\/start/i.test(paymentPage.url())) {
    await Promise.race([
      paymentPage.locator('input[name="paymode"][value="nb"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('text=/Net ?Banking/i').first().waitFor({ state: 'visible', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('#txnStateDropdownToggle').first().waitFor({ state: 'visible', timeout: 45000 }).catch(() => {}),
      paymentPage.waitForTimeout(45000),
    ]);

    await setRadio(paymentPage, 'input[name="paymode"][value="nb"]', 45000).catch(() => {});
    await clickVisibleWithOverlayGuard(paymentPage, [
      'article:has-text("NetBanking")',
      'article:has-text("Net Banking")',
      'text=/Net ?Banking/i',
      'button:has-text("Net Banking")',
      'button:has-text("NetBanking")',
      'label:has-text("Net Banking")',
      '[role="tab"]:has-text("Net Banking")',
      'span:has-text("Net Banking")',
    ], 20000).catch(() => false);
    await paymentPage.waitForTimeout(1000);

    await clickVisibleWithOverlayGuard(paymentPage, [
      'img[id="179"]',
      '[id="179"]',
      'article:has-text("Axis")',
      'text=Axis',
      'button:has-text("Axis")',
      'span:has-text("Axis")',
    ], 45000);
    await paymentPage.waitForTimeout(1000);

    const gatewayPopup = await waitForChildWindow(
      paymentPage,
      async () => {
        await clickVisibleWithOverlayGuard(paymentPage, [
          'article:has-text("proceed to pay")',
          'article:has-text("Proceed to Pay")',
          'button:has-text("Proceed")',
          'button:has-text("Pay")',
          'button:has-text("Continue")',
          'input[type="submit"][value*="Proceed"]',
          'input[type="submit"][value*="Pay"]',
          'input[type="button"][value*="Proceed"]',
          'input[type="button"][value*="Pay"]',
        ], 15000).catch(() => false);
      },
      30000
    );

    if (gatewayPopup) {
      console.log('ℹ️ HDFC transaction-state simulator opened in a child window.');
      paymentPage = gatewayPopup;
      await paymentPage.bringToFront().catch(() => {});
    }

    const simulatorPage = await resolveGatewaySimulatorPage(paymentPage, 45000);
    if (simulatorPage) {
      paymentPage = simulatorPage;
      await paymentPage.bringToFront().catch(() => {});
    }

    await Promise.race([
      paymentPage.locator('#txnStateDropdownToggle').first().waitFor({ state: 'visible', timeout: 20000 }).catch(() => {}),
      paymentPage.locator('#submitButton').first().waitFor({ state: 'visible', timeout: 20000 }).catch(() => {}),
      paymentPage.waitForTimeout(3000),
    ]);

    const statusSelected = await selectGatewayStatus(paymentPage, 'CHARGED', 20000).catch(() => false);
    if (!statusSelected) {
      throw new Error(`HDFC simulator dropdown not found in child window. Current URL: ${paymentPage.url()}`);
    }
    await paymentPage.waitForTimeout(500);

    const submitted = await clickVisibleWithOverlayGuard(paymentPage, [
      '#submitButton',
      'button:has-text("Submit")',
    ], 30000).catch(() => false);
    if (!submitted) {
      throw new Error(`HDFC simulator submit button not found in child window. Current URL: ${paymentPage.url()}`);
    }
  } else if (/paytm|theia|processTransaction/i.test(paymentPage.url())) {
    await Promise.race([
      paymentPage.locator('input[name="paymode"][value="nb"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.locator('input[name="paymode"]').first().waitFor({ state: 'attached', timeout: 45000 }).catch(() => {}),
      paymentPage.waitForTimeout(45000),
    ]);

    await setRadio(paymentPage, 'input[name="paymode"][value="nb"]', 45000);
    await paymentPage.waitForTimeout(1000);

    const bankSelectors = [
      'text=ICICI',
      'text=HDFC',
      'text=SBI',
      'text=Axis',
      'button:has-text("ICICI")',
      'button:has-text("HDFC")',
    ];
    await clickVisibleWithOverlayGuard(paymentPage, bankSelectors, 20000).catch(() => false);
    await paymentPage.waitForTimeout(500);

    await clickVisibleWithOverlayGuard(paymentPage, [
      'button:has-text("PAY ₹")',
      'button:has-text("PAY Rs")',
      'button:has-text("PAY")',
    ]);
  }

  let bankPage = paymentPage;
  for (let attempt = 0; attempt < 10; attempt += 1) {
    const candidate = await getActivePage();
    const candidateUrl = candidate.url();
    if (/mockbank|request1\.jsp|bankFormatter|smartgateway|pay\/response|hdfc/i.test(candidateUrl)) {
      bankPage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await bankPage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});

  if (/mockbank|request1\.jsp|bankFormatter/i.test(bankPage.url())) {
    await clickVisibleWithOverlayGuard(bankPage, [
      'button.btn.btnd',
      'button:has-text("Successful")',
      'button span:has-text("Successful")',
    ], 20000);
  }

  let responsePage = bankPage;
  for (let attempt = 0; attempt < 30; attempt += 1) {
    const candidate = await getActivePage();
    if (/paytmResponseAfterStatus|responseAPIRequest|continuePayment|hdfcOrderStatusAPIReqRes|pay\/response/i.test(candidate.url())) {
      responsePage = candidate;
      break;
    }
    await page.waitForTimeout(1000);
  }

  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(1500);

  if (/hdfcOrderStatusAPIReqRes|pay\/response/i.test(responsePage.url())) {
    responsePage = await waitForPostPaymentReturn(responsePage, 90000);
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
  }

  if (/responseAPIRequest/i.test(responsePage.url())) {
    await Promise.race([
      responsePage.waitForURL(/paytmResponseAfterStatus|continuePayment|hdfcOrderStatusAPIReqRes/i, { timeout: 70000 }).catch(() => {}),
      responsePage.waitForTimeout(65000),
    ]);
    responsePage = await getActivePage();
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
  }

  if (/paytmResponseAfterStatus|continuePayment/i.test(responsePage.url())) {
    await clickVisibleWithOverlayGuard(responsePage, [
      '#continuePayment',
      'button:has-text("Continue")',
      'input[type="submit"][value*="Continue"]',
    ]);
    await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
    await responsePage.waitForTimeout(1500);
    responsePage = await getActivePage();
  }

  await responsePage.waitForLoadState('domcontentloaded', { timeout: 30000 }).catch(() => {});
  await responsePage.waitForTimeout(1500);
  return responsePage;
}

async function getVisibleActionControls(page) {
  return page.evaluate(() => {
    const isVisible = (element) => {
      if (!element) return false;
      const style = window.getComputedStyle(element);
      if (style.display === 'none' || style.visibility === 'hidden') return false;
      const rect = element.getBoundingClientRect();
      return rect.width > 0 && rect.height > 0;
    };

    return Array.from(
      document.querySelectorAll('button, input[type="submit"], input[type="button"], a.btn, a.button')
    )
      .filter((element) => isVisible(element))
      .map((element) => ({
        id: element.id || '',
        name: element.getAttribute('name') || '',
        type: element.getAttribute('type') || element.tagName.toLowerCase(),
        text: (element.innerText || element.textContent || element.getAttribute('value') || '')
          .replace(/\s+/g, ' ')
          .trim(),
      }))
      .filter((control) => control.id || control.name || control.text);
  });
}

async function advancePastConfirmationStep(page, index, individual49A = {}) {
  await page.waitForLoadState('domcontentloaded', { timeout: 10000 }).catch(() => {});
  await page.waitForTimeout(1200);

  if (await hasDemandDraftStepAvailable(page)) {
    console.log(
      `ℹ️ IND_ACK_TC${index + 1} payment step already available after final submit; confirm click not required.`
    );
    return;
  }

  const currentUrl = page.url();
  const onConfirmationPage = /fullFormSave\.html/i.test(currentUrl);
  if (!onConfirmationPage) {
    return;
  }

  for (let reviewStep = 0; reviewStep < 20; reviewStep += 1) {
    if (await hasDemandDraftStepAvailable(page)) {
      return;
    }

    const confirmButton = page.locator('#confirmSubmit').first();
    if ((await confirmButton.count().catch(() => 0)) > 0) {
      const aadhaarFirstEight = String(individual49A?.aadhaarFirstEight || '').trim();
      if (aadhaarFirstEight) {
        const aadhaarFirstEightInput = page.locator('#aadhaarNo_1').first();
        if ((await aadhaarFirstEightInput.count().catch(() => 0)) > 0) {
          await aadhaarFirstEightInput.fill(aadhaarFirstEight.slice(0, 8), {
            timeout: 10000,
          }).catch(async () => {
            await page.evaluate((value) => {
              const input = document.querySelector('#aadhaarNo_1');
              if (!(input instanceof HTMLInputElement)) return;
              input.value = String(value || '').slice(0, 8);
              input.dispatchEvent(new Event('input', { bubbles: true }));
              input.dispatchEvent(new Event('change', { bubbles: true }));
              input.dispatchEvent(new Event('blur', { bubbles: true }));
            }, aadhaarFirstEight);
          });
          await page.keyboard.press('Tab').catch(() => {});
        }
      }

      console.log(`ℹ️ IND_ACK_TC${index + 1} clicking #confirmSubmit on confirmation page.`);
      await confirmButton.click({ timeout: 10000 });
      await page.waitForTimeout(1500).catch(() => {});
      if (await hasDemandDraftStepAvailable(page)) {
        return;
      }
      if (page.isClosed()) {
        return;
      }
      if (!/fullFormSave\.html/i.test(page.url())) {
        return;
      }
    }

    const nextControl = page
      .locator(
        'a:has-text("Next"), button:has-text("Next"), input[type="button"][value*="Next"], input[type="submit"][value*="Next"]'
      )
      .first();
    if ((await nextControl.count().catch(() => 0)) > 0) {
      const beforeUrl = page.url();
      console.log(
        `ℹ️ IND_ACK_TC${index + 1} advancing confirmation review step ${reviewStep + 1} with Next.`
      );
      await nextControl.click({ timeout: 10000 }).catch(() => {});

      await Promise.race([
        page.waitForURL((url) => !/fullFormSave\.html/i.test(url.toString()), {
          timeout: 2500,
        }).catch(() => {}),
        page.waitForTimeout(1200).catch(() => {}),
      ]);

      if (page.isClosed()) {
        return;
      }

      if (await hasDemandDraftStepAvailable(page)) {
        return;
      }

      if (!/fullFormSave\.html/i.test(page.url())) {
        return;
      }

      if (page.url() === beforeUrl && reviewStep >= 2) {
        console.log(
          `⚠️ IND_ACK_TC${index + 1} confirmation review still on the same page after ${reviewStep + 1} Next click(s); continuing review attempts.`
        );
      }

      continue;
    }

    break;
  }

  const fallbackSelectors = [
    'button:has-text("Confirm")',
    'input[type="submit"][value*="Confirm"]',
    'input[type="button"][value*="Confirm"]',
    'button[id*="confirm" i]',
    'input[id*="confirm" i]',
    'button[name*="confirm" i]',
    'input[name*="confirm" i]',
    'button:has-text("Proceed")',
    'input[type="submit"][value*="Proceed"]',
    'button:has-text("Continue")',
    'input[type="submit"][value*="Continue"]',
  ];

  for (const selector of fallbackSelectors) {
    const candidate = page.locator(selector).first();
    const count = await candidate.count().catch(() => 0);
    if (!count) continue;

    console.log(
      `ℹ️ IND_ACK_TC${index + 1} clicking post-save fallback control: ${selector}`
    );
    await candidate.click({ timeout: 10000 }).catch(() => {});
    await page.waitForTimeout(1500).catch(() => {});

    if (await hasDemandDraftStepAvailable(page)) {
      return;
    }

    if (page.isClosed()) {
      return;
    }

    if (!/fullFormSave\.html/i.test(page.url())) {
      return;
    }
  }

  const controls = await getVisibleActionControls(page).catch(() => []);
  throw new Error(
    `Confirmation page loaded without usable confirm control. URL: ${page.url()} Visible controls: ${JSON.stringify(
      controls
    )}`
  );
}

function isRecoverablePageClosure(error) {
  const message = String(error?.message || error || '').toLowerCase();
  return (
    message.includes('target page, context or browser has been closed') ||
    message.includes('page.waitfortimeout: target page, context or browser has been closed') ||
    message.includes('browsercontext.close: target page, context or browser has been closed') ||
    message.includes('test was interrupted')
  );
}

function normalizePhysicalPanCardRequired(value) {
  const normalizedValue = String(value ?? '')
    .trim()
    .toUpperCase();

  if (['N', 'NO', 'FALSE'].includes(normalizedValue)) return 'N';
  if (['Y', 'YES', 'TRUE'].includes(normalizedValue)) return 'Y';
  return 'Y';
}

async function captureTerminalFailureMessage(page) {
  try {
    const extractVisibleErrorText = async () => {
      const candidateTexts = await page.evaluate(() => {
        const isVisible = (element) => {
          if (!element) return false;
          const style = window.getComputedStyle(element);
          if (style.display === 'none' || style.visibility === 'hidden') return false;
          const rect = element.getBoundingClientRect();
          return rect.width > 0 && rect.height > 0;
        };

        const selectors = [
          '.alert-danger',
          '.text-danger',
          '.error',
          '.help-block',
          '.text-red',
          'font[color="red"]',
          '[style*="color:red"]',
          '[style*="color: red"]',
        ];

        return selectors
          .flatMap((selector) => Array.from(document.querySelectorAll(selector)))
          .filter((element, index, elements) => elements.indexOf(element) === index)
          .filter((element) => isVisible(element))
          .map((element) => (element.textContent || '').replace(/\s+/g, ' ').trim())
          .filter(Boolean);
      });

      return candidateTexts;
    };

    const bodyText = ((await page.locator('body').innerText()) || '')
      .replace(/\s+/g, ' ')
      .trim();
    const candidateTexts = [...(await extractVisibleErrorText()), bodyText].filter(Boolean);

    const exactMessagePatterns = [
      /demographic verification error,? please try after some time\.? if error persists,? then kindly contact\s+[^.\n]+\.?/i,
      /we are unable to proceed with your online pan application due to following reason:[\s\S]*?(?=\s{2,}|$)/i,
      /mismatch in any one or more of the following fields as per pan application[\s\S]*?(?=\s{2,}|$)/i,
      /kindly visit designated tin-fc\/pan centre[\s\S]*?(?=\s{2,}|$)/i,
    ];

    for (const text of candidateTexts) {
      for (const pattern of exactMessagePatterns) {
        const match = String(text).match(pattern);
        if (match && match[0]) {
          return match[0].replace(/\s+/g, ' ').trim();
        }
      }
    }

    const knownFailurePatterns = [
      /demographic verification error/i,
      /we are unable to proceed with your online pan application due to following reason:/i,
      /mismatch in any one or more of the following fields as per pan application/i,
      /kindly visit designated tin-fc\/pan centre/i,
    ];

    const fallbackText = candidateTexts.find((text) =>
      knownFailurePatterns.some((pattern) => pattern.test(text))
    );
    if (fallbackText) {
      return fallbackText.replace(/\s+/g, ' ').trim();
    }

    return null;
  } catch (e) {
    console.log(`⚠️ Terminal failure message capture failed (non-blocking): ${e.message}`);
    return null;
  }
}

module.exports = {
  captureTokenNumber,
  getBlankMandatoryFields,
  hasDemandDraftStepAvailable,
  waitForBlockingOverlayToClear,
  clickVisibleWithOverlayGuard,
  payThroughTestGateway,
  getVisibleActionControls,
  advancePastConfirmationStep,
  isRecoverablePageClosure,
  normalizePhysicalPanCardRequired,
  captureTerminalFailureMessage,
};
