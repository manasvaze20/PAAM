# PAAM Automation — NSDL PAN Full-Form (Playwright + JS)

Data-driven Playwright suite for the NSDL **PAAM** PAN application portal. Each Excel row = one test case; the spec fills the multi-page form, captures dialog/inline errors, and writes results (token number, acknowledgement number, PDF path, errors) to a **separate** result workbook.

Context below was rebuilt (2026-12-12) from the old GitHub Copilot chats (Mar–Apr 2026, when the project lived in `E:\NSDL\Playwright Automation`), the Copilot CLI session of 2026-09-01, Copilot's repo memories, and the current code. Raw history: [docs/copilot-history/](docs/copilot-history/).

## Environment
- **UAT (default, hardcoded everywhere):** `https://172.19.75.207/paam/endUserRegisterContact.html`
- **Preprod (old):** `https://172.19.75.158/...` — removed from all specs on 2026-09-01. The env override `PAAM_BASE_URL` was also removed on request. If a run "redirects to 158", look for a hardcoded URL — the AckGen flow navigates from [pages/PANApplicationForm.js:269](pages/PANApplicationForm.js#L269), not the spec.
- Self-signed cert → `ignoreHTTPSErrors: true`. Environment is often unstable (server/payment outages); confirm before "fixing" code for env failures.
- Stack: Node, `@playwright/test` ^1.57, `xlsx` ^0.18.5, `pdfjs-dist` (reads ack number from the downloaded PDF). CommonJS (`require`).
- Git: remote `github.com/manasvaze20/PAAM`; user works on branch `manas` (main is the initial commit only).

## How the user runs things
- Almost always **`--workers=1`**, often `--headed`, single spec. Commands must run in the **visible VS Code terminal** (user insisted), not a hidden shell. VS Code task `run-ackgen-headed-uat` exists in [.vscode/tasks.json](.vscode/tasks.json).
- Typical asks: "run TC_05 in headed mode using worker 1", "run TC_40 to TC_45", "run all test cases using worker 1", "run LLP field test cases".
- Filtering via env vars (PowerShell `$env:X='...'`):
  - `ACK_TC_MIN` / `ACK_TC_MAX` (fallback `HUF_TC_MIN/MAX`) — TC number range
  - `FILTER_FIELDS` — run only cases for given field(s)/category
  - `ACK_OUTPUT_FILE` (fallback `HUF_OUTPUT_FILE`) — output workbook override
  - CR spec: `CRNONINDIVIDUAL49A_INPUT_FILE`, `CRNONINDIVIDUAL49A_TC_MIN/MAX`; regression spec: `REG_TC_MIN/MAX`, `REG_OUTPUT_FILE`
- Trace and video are **off** (user request); screenshots only on failure (plus the framework's own `test-results/error-screenshots/`).

## Specs that matter (newest/active first)
Folders: input workbooks live in `testdata/<folder>/`: `SanityFlows/` (the 4 AckGen workbooks plus the e-KYC and e-Sign ones, used by the 6 specs in `tests/SanityFlows/`), `CR - Non Individual/`, `New Non-individual (Form 94)/`, `New non-Individual Foreign (Form 96)/`; every result workbook is written to `output excel/` (was `data/` until 2026-12-12); MIS campaigns in `output excel/MIS/`.

## Test cases, assertions and MIS (since 2026-12-12)
- The 9 data-driven specs below (all except the legacy ones) list **every Excel row as an explicit `test(...)`**, grouped in one `test.describe` per Excel `Field`, between `// <generated-test-cases>` markers. Each test: `const result = await runTestCase(page, "<Test_case_no>"); expect(result).toHaveExpectedResult("<Expected Error message>");`.
- The blocks are generated from the workbook: after adding/removing/editing Excel rows run `node scripts/generate-test-cases.js` (`--check` reports stale specs). Never hand-edit between the markers. Rows not yet in the spec still run under "Not yet listed in the spec".
- The flow itself is the unchanged old test body, now `async function executeTestCase(page, row, index)` in each spec. Helpers: [utils/testCases.js](utils/testCases.js).
- Assertion rules (`evaluate` in utils/testCases.js), from column `Expected Error message`: "...should accept data" → no dialog/inline error; "Acknowledg(e)ment number should be generated" → ack captured; "Token ... generated" → token captured; "OTP page should be displayed" → the flow stopped at the OTP page (e-KYC / e-Sign); anything else → that dialog/inline error shown (case/punctuation-insensitive). `ENV:`/`Skipped:` results and exceptions are FAIL ("not verified"). The verdict overrides the body's TestResult; output workbook also gets `Expected_Result` and `Assertion`. `FORCE_PASS_TEST_CASES` in ExcelTestDataManager no longer affects the final verdict.
- Test_case_no in the AckGen workbooks (renamed by the user 2026-12-13): 49A = `Form94_<block>_TC_01..08` (Company = `Form94_C_TC_*`), 49AA = `Form96_<block>_TC_01..08`, Individual = `Form93_individual_TC_01..45`, e-KYC = `Form93_eKYC_TC_01..12`, e-Sign = `Form93_eSign_TC_01..12`; CR keeps `CR_<block>_TC_*`. `ACK_TC_MIN/MAX` in these three specs uses the last number of the ID. A Test_case_no repeated in a workbook is told apart by Excel row (`{ row: N }`); none of the AckGen workbooks has repeats now.
- **MIS after every run, from any terminal** ([reporters/mis-reporter.js](reporters/mis-reporter.js), enabled in playwright.config.js). Where it goes depends on the spec:
  - **Form 93 e-KYC / e-Sign** (user request 2026-12-14: these two are *not* SanityFlow specs, although the files are in `tests/SanityFlows/`): same reports, one folder per run in `test-results/<yyyy-mm-dd_HH-MM>/`, files named `Form93_<ENV>_...`, plus `otp-pages/`; `history.csv` and `form93.log` in `test-results/`. Playwright's own output folder is `test-results/artifacts/` (playwright.config.js): never set it back to `test-results/`, Playwright empties it before every run and would delete these reports. The reporter empties `error-screenshots/`, `screenshots/`, `run-state/` and `downloads/` at run start. Which spec goes where: `STORES` / `storeOfSpec` in [utils/mis/lib.js](utils/mis/lib.js).
  - `MIS_ENVIRONMENT="VT (<address>)"` sets the environment shown in the SanityFlow / Form 93 reports and file names (default UAT).
  - **SanityFlow** (the other specs in `tests/SanityFlows/`): one folder per run, `test-results-sanityflow/<yyyy-mm-dd_HH-MM>/` (same layout as BimaSugam's `test-results-sanityflow`): `SanityFlow_UAT_MIS_Report_<date>.html`, `SanityFlow_UAT_Run_Summary_<date>.xlsx`, `SanityFlow_UAT_Output_<date>.xlsx` (sheet SanityFlow = one row per test with status, actual, ack/token number, PDF link, likely cause, execution date/by/time; plus one sheet per form with its output workbook rows), `sanityflow-uat-<stamp>.log`, `report-output.txt`, `rerun-failures.txt`, `acknowledgements/` (the ack PDFs: the reporter creates the run folder in onBegin and passes it to the workers in `PAAM_SANITY_RUN_DIR`; the 4 AckGen specs save straight there via `ackPdfDir()` in utils/mis/lib.js, falling back to `test-results/downloads/acknowledgements/` when MIS is off), `run-0/` (parsed.json, output-excel/, evidence/). Root: `history.csv` (one line per run) and `sanityflow.log`. Code: [utils/mis/sanity.js](utils/mis/sanity.js). A rerun gets its own folder (no campaign merging for SanityFlow).
  - **Stopped runs:** results are journaled in `output excel/MIS/.pending/` as each test ends (evidence + PDFs copied at once, because the next run empties those folders). Ctrl+C → reports for the finished tests, the rest "not run". Killed run (terminal closed) → the next run builds its reports first, or `npm run mis:recover`.
  - **Other specs:** campaign `output excel/MIS/<spec>_<date>/` holds the HTML MIS report, `_Run_Summary_` workbook, `_Merged_Final.xlsx` (latest result of every row across full run + reruns), `rerun-failures.txt` (command for open failures), `run-<k>/` copies + evidence. Same spec same day = same campaign (first run = Full run, later = Rerun k). Env: `MIS_NEW_CAMPAIGN=1`, `MIS_CAMPAIGN=<name>`, `MIS_RUN_LABEL`, `MIS_SCOPE`, `MIS_DISABLE=1`. A CLI `--reporter=...` replaces config reporters (add `./reporters/mis-reporter.js` to keep MIS). List / rebuild: `npm run mis` / `node scripts/mis-report.js <sanity-run-folder or campaign>`. npm scripts: `test:sanity` (all SanityFlows specs, headed, 1 worker), `mis`, `mis:recover`, `test-cases`, `test-cases:check`. Test-only env: `MIS_SANITY_DIR`, `MIS_RESULTS_DIR`, `MIS_PENDING_DIR`, `MIS_SANITY_SPECS`. Report code in [utils/mis/](utils/mis/) (template ported from the BimaSugam framework's module-run-report skill; failure causes in utils/mis/reason-rules.json).

| Spec | Purpose | Input workbook (`testdata/`) |
|---|---|---|
| [AckGen-Fullform_CR_NonIndividual.spec.js](tests/SanityFlows/AckGen-Fullform_CR_NonIndividual.spec.js) | CR non-individual flow to **ack number + PDF**. Most recent work (CR_BOI_*, CR_LLP_* cases). | `FullformACKGEN_CR_Non_Individual.xlsx` |
| [AckGen-Fullform49AIndividualPhysical.spec.js](tests/SanityFlows/AckGen-Fullform49AIndividualPhysical.spec.js) | 49A **Individual** physical: Aadhaar, single parent, new payment flow | `FullFormACKGEN_Individual_Physical-(49A).xlsx` |
| [AckGen-Fullform49AIndividualEKYC.spec.js](tests/SanityFlows/AckGen-Fullform49AIndividualEKYC.spec.js) | 49A Individual (Form 93) **e-KYC**, up to the OTP page | `FullFormACKGEN_Individual_eKYC-(49A).xlsx` |
| [AckGen-Fullform49AIndividualESign.spec.js](tests/SanityFlows/AckGen-Fullform49AIndividualESign.spec.js) | 49A Individual (Form 93) **e-Sign** (scan, upload, eSign), up to the OTP page | `FullFormACKGEN_Individual_eSign-(49A).xlsx` |
| [AckGen-Fullform49AANonIndividual.spec.js](tests/SanityFlows/AckGen-Fullform49AANonIndividual.spec.js) | 49AA (foreign) non-individual to ack + PDF | `FullFormACKGEN_Non_Individual_AOP-(49AA).xlsx` |
| [AckGen-Fullform49ANonIndividual.spec.js](tests/SanityFlows/AckGen-Fullform49ANonIndividual.spec.js) | 49A non-individual (AOP/LLP/GOV/FIRM/BOI/AJP/HUF) to ack + PDF | `FullFormACKGEN_Non_Individual_AOP-(49A).xlsx` |
| [MCA_PAN/MCAPAN.spec.js](tests/MCA_PAN/MCAPAN.spec.js), [MCA_TAN/MCATAN.spec.js](tests/MCA_TAN/MCATAN.spec.js) | MCA PAN / TAN **SOAP** requests via the SOAP tester (`SOAP_UI_URL` in `.env`), templates in `testdata/soap_templates/`, logs in `MCAlogs/`. `npm run test:mcapan` / `test:mcatan`. Moved from the project root into `tests/` on 2026-12-14 so Playwright finds them. | `MCA_PAN.xlsx`, `MCA_TAN.xlsx` |
| [CR_Fullform_Non-Individual49A.spec.js](tests/CR_Fullform_Non-Individual49A.spec.js) | CR field validation up to token (CR_TC_*); no RA section | `CR_FullForm_Non_Individual_AOP-(49A).xlsx` |
| [Fullform_Regression_49A_NonIndividual.spec.js](tests/Fullform_Regression_49A_NonIndividual.spec.js) | Field-level **early-exit** regression up to `#submitFormSTM` | `Old_FullForm_Non_Individual_Association of Persons-(49A).xlsx` |
| `Fullform_HUF_Automate`, `Fullform_GOV_LP_Automate`, `Fullform_NonIndividual_49AA`, `AOP_Negative`, `FULLFORM_AOP_AUTOMATE` | Earlier token-generation flows | `FullForm_Non_Individual_AOP-(49A/49AA).xlsx` |

Legacy / scratch (don't extend): `TGFieldTestcases*`, `Fullform_AOP*.spec.js`, `Applicant_*`, `lastname1`, `Fullform Test`, `Fullform_UAT`, `TINFC_*`, `TEST_TEMPLATE`, `pages/TokenGeneration.js`.

Shared code: [pages/PANApplicationForm.js](pages/PANApplicationForm.js) (POM, ~3000 lines, used by AckGen specs) and [pages/ExcelTestDataManager.js](pages/ExcelTestDataManager.js) (Excel I/O). Most big specs also carry a lot of inline flow logic. [scripts/](scripts/) has small helpers (list Excel headers, print results, dry-run load).

## Form 93 e-KYC and e-Sign (built 2026-12-13, up to the OTP page)
- Both specs are thin; the flow is [utils/form93/paperlessFlow.js](utils/form93/paperlessFlow.js) with helpers copied from the physical spec in [utils/form93/steps.js](utils/form93/steps.js). Same env filters as the AckGen specs.
- **Status:** all 24 cases pass against an offline copy of the portal pages (2026-12-14, reports marked OFFLINE); not yet verified on UAT. UAT trial of TC_01 of both on 2026-12-14 (approved by the user), stopped because UAT was unstable: e-KYC got "Your Request cannot be processed. Please try after sometime.", then `registerEndUser.html` hung; e-Sign opened the form but the new DigiLocker announcement (`#digilockerPopup`) covered it. The flow now closes that popup (checked offline only). No payment was reached. **Next step:** rerun TC_01 of both when the user says UAT is stable. On UAT e-KYC is now the preselected mode, so the saved form HTML is older than the live form; the physical spec does not handle the popup yet. The user will run on the **VT environment, where the OTP is bypassed**; the steps after the OTP are to be built there. Then: change the base URL (pages/PANApplicationForm.js), extend `advanceToOtpPage`, and set the expected result to "Acknowledge number should be generated".
- The flow never presses a Send/Generate OTP button. It saves the OTP page as png/html/json in `test-results/<run>/otp-pages/`. If the portal skips the OTP page, the case fails with "No OTP page: … went straight to the acknowledgement page".
- Modes: `#eVerfication4` (K) e-KYC, `#eVerfication3` (E) e-Sign, `#eVerfication1` (N) physical. Select the mode **first**: it clears the address and proofs. Neither is available for minors or with an RA.
- e-KYC: the form locks address, proofs, RA = No and Name as per Aadhaar; `#consentEkyc` must be Y; `#res_pin_code_ekyc` (AO Code tab) is asked unless income is Salary; capacity "Representative Assessee" is rejected.
- e-Sign: Aadhaar last 4 digits and Name as per Aadhaar are mandatory; the photo, signature and document "Upload" buttons save the form and reload the page.
- Do not click RA = "No" when it is already selected: the form then asks for the RA title. The later tabs are outside the `<form>` element in the DOM: use `form.elements`, not `#fullForm input`.
- Salary / Business need the office name and address; "No income" needs them blank.
- Upload files: `testdata/Upload-files/` (user's files; the Excel holds the file name) and `testdata/Upload-files/dummy/` (valid generated ones, use `dummy/<name>`).

## Output and results rules (user requirements)
- **Never write results into the input workbook.** The user lost a data workbook this way once. Output goes to a new file: `<input>_Results_Run_<date>_<time>.xlsx` (filters may add e.g. `_SelectedTCs_` or `_TC40_TC45_`).
- **One run = one output workbook.** Within a run (even across worker restarts or failures) keep appending to the same file; a new run must never overwrite an older one. Run state lives in `test-results/run-state/`.
- Result columns: `TestResult`, `ActualError`, `ExecutedAt` (12-hour time with current date), `Token_Number`, `Acknowledgement_Number`, `Downloaded_PDF_Path`.
- On any error: capture the message (dialog or red inline/banner text) plus a screenshot, write it to `ActualError` for that TC, **stop that TC and continue with the next**. Don't report a generic "PDF download failed" when the page shows a real error (e.g. Aadhaar "Demographic verification error…").
- PDFs are saved to the SanityFlow run folder `test-results-sanityflow/<yyyy-mm-dd_HH-MM>/acknowledgements/` (user request 2026-12-12; was `test-results/downloads/acknowledgements/`, still the fallback with MIS off), renamed with the ack number (no `ACK_PENDING` names). The PDF password is the DOB without separators (`08/02/1993` → `08021993`); the ack number is read from the PDF, not from page text (which once captured the word "wledgement").

## Form and business rules learned (keep these)
- **Early-exit field testing** (regression/CR specs): each field's test cases take their value from a mapped column. Fill, Tab out, check dialog/inline error → write the error, or "Field accepts data" if none, then end the TC. Blank value → go to `#submitFormSTM` and capture the errors raised at submit. Token is captured after `#submitForm` into `Token_Number`.
- Always **Tab out** after filling (`#date_of_birth_reg` especially); many validations only fire on blur.
- Mobile/Aadhaar/PIN values: cast with `String()` to keep leading zeros.
- **Address of communication** (`Add_of_com`): Residence (`#add_comm`, R) or Office (`#add_comm_ofc`, O). For 49A Individual there is also RA. Fill **only** the chosen address block, skip the other.
- **Country ≠ INDIA** (residence/office/communication): state turns into "outside India", PIN autofills `999999`, Zip is enabled → skip state and PIN, fill Zip only. INDIA → fill state and PIN, skip Zip.
- **RA section** order: Choose? (PAN/Aadhaar radio, Excel column AM) → PAN or Aadhaar input → First/Middle/Last → Flat → Area/Town → State → Pin → Zip → Country code → Mobile → STD → Landline → Email → RA Proof of identity / Proof of address. The PAN radio is selected by default; switch to `#ra_aadhaar_Id` right after the main landline when `Choose?` = Aadhaar. Fill only the field that matches the radio (`representativePan_Id` vs `representativeAadhaar_Id`). The RA pincode must not be blank, or final submit fails.
- `Appointing Representative Assessee?` = N → skip all RA fields and go to the AO code page.
- `email_id` on the main form is prefilled/readonly → ignore the Excel email column there. `RA_Email` is a different field and column.
- `verifierName` autofills `declarationName`; skip `declarationName` when disabled. When Declaration/capacity = **Self**, skip `verifierName`. 49AA capacity options are Representative Assessee / Authorized Representative (not "Self"). After choosing Authorized Representative, go straight to `#verifierPlace`.
- Registration no. `#reg_num`: not present for **GOVERNMENT / LOCAL AUTHORITY**, removed for **HUF** (2026-03-30), but **required for LLP**, or the app stays on `fullFormSave.html`.
- HUF only: fill `Proof of date of birth` (`proof_dob_code`); ignore it for other categories.
- `Whether Physical PAN Card is required?` Y/N and `Income_checkbox` (source of income, column N) come from Excel; don't hard-code "No income".
- Country-code select2 dropdowns (`tel_num_isd_code`, `tel_num_isdcode`) are separate fields mapped to separate columns. Check the header, not the letter, because columns shift when the user inserts new ones (e.g. TIN `#tin_num` was added after Landline).
- 49AA: the two citizenship-country dropdowns (`countryCitizenShip49AApath` and one other) were removed from the UI and are ignored.
- 49A Individual: first/middle name are columns F/G; Aadhaar first 8 digits and last 4 digits are entered after `#submitFormSTM`. If both are blank, skip "Name as per Aadhaar". Single parent flag: N → fill both parents; Y → pick Mother/Father radio and fill only that parent; skip "parent name on PAN card" when Y.
- **Payment (test gateway):** OTHER PAYMENT MODES → HDFC/Juspay → NetBanking → Axis → Proceed → child window: dropdown `txnStateDropdownToggle` = **CHARGED** → Submit → success → Continue → (individual: consent checkbox → Authenticate → Generate and Print) → download PDF.
- Known flake: 49AA HUF/LLP/GOV/FIRM confirmation page sometimes shows only Save Draft/Back/Next (`advancePastConfirmationStep`, ~line 864 of the 49AA spec).

## Known tech debt
- [playwright.config.js](playwright.config.js) was cleaned up on 2026-12-12 (single `use`, `screenshot: only-on-failure`, list + html + MIS reporters). Timeout is still 30 min per test, a leftover from when one test looped over all rows.
- `executeTestCase` bodies keep their original 8-space indentation from the old `test(...)` callback.
- [.github/copilot-instructions.md](.github/copilot-instructions.md) and the `*_GUIDE/SUMMARY/OVERVIEW.md` docs are from Feb 2026 and outdated (old URL, old spec list).
- Copilot's memory says `ExcelTestDataManager` merges existing output rows before writing. That merge isn't obvious in the current file, so verify before relying on it.
- Large specs duplicate flow logic instead of sharing it through the POM.
