const {test,expect} = require('@playwright/test')
const { config } = require("../../config/config.js");

test('Fullform non-individual', async ({page}) =>
{

    page.on('dialog', async dialog => {
  const dialogText = dialog.message();  // ✅ CAPTURE TEXT
  
    console.log(`Dialog text: "${dialogText}"`);
    expect(dialogText).toBe('Enter valid Last Name.');
    await dialog.accept();
});

        await page.goto(config.baseURL)
        console.log(await page.title());
        await page.getByText('Allow all').click();
        await page.locator('#type').selectOption("New PAN - Indian Citizen (Form 49A)");
        await page.selectOption('#cat_applicant1','ASSOCIATION OF PERSONS');
        //await page.selectOption('#rvNameInitials','');
        await page.locator('#l_name_end').fill("VAZE~").then(() => page.keyboard.press('Tab'));
     
})