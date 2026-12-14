const {test} = require('@playwright/test')

    test ('Fullform test', async ({page})=>
    {
        await page.goto("https://test.assisted-service.egov.proteantech.in/PanApplication/")
        console.log(await page.title());
        await page.evaluate(element=>element.click(),await page.locator('#ekycmode').elementHandle());
        await page.locator('.step-order').getByText('AO Code').click();
        await page.getByRole('button',{name: 'Submit'}).click();
       //await page.waitForTimeout(1000000);
       await new Promise(() => {});
        //const element = page.locator('xpath=//button[@name="login"]');
        //await element.click();

       //await page.locator('.downloadButtons button2').getByText('I Agree').click();
        // await promise.all  [
       // await page.getByRole('button',{name: 'Submit'}).click();
       //  ]);



        //const ekycmodeRadio = page.locator('#ekycmode');
        //await ekycmodeRadio.check();
        //await page.locator('#authMobile').fill("8097548687");
        //await page.locator('#submitAuthMobile').first().click();
      
        
});
