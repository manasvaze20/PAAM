const {test,expect} = require('@playwright/test')
const { config } = require("../../config/config.js");

test('TINFC non-individual', async ({page})=>
{
        await page.goto(new URL("login.html", config.baseURL).href)
        console.log(await page.title());
        await page.getByText('Allow all').click();

        await page.locator('#userID').fill("831550101");
        await page.locator('#password').fill("NSDL@1234");
        await page.locator('#captcha').fill("OPAAM");
        await page.locator('#submit_btn').click();
        await page.getByRole('button', { name: '  I Agree  ' }).click();
        await page.check('#emailId');


        await new Promise (() => {});
        })