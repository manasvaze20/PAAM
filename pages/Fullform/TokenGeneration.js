class TokenGeneration{

    constructor ( page ){

        this.page = page
        this.panTypeValue_dropdown = page.locator('#type')
        this.category = page.locator('#select2-cat_applicant1-container');
        this.lastName = page.locator('#l_name_end');
        this.DOB = page.locator('#date_of_birth_reg')
        this.Email_ID = page.locator('#email_id2');
        this.Mobile_no = page.locator('#rvContactNo');
        this.consent = page.locator('#consent');
        this.submit_button = page.locator('#submitForm');
    }

    async TokenGenerate(panTypeValue_dropdown,category,lastName,DOB,Email_ID,Mobile_no){
        
        await this.panTypeValue_dropdown.selectOption(panTypeValue_dropdown);
        await this.category.selectOption(category);
        await this.lastName.fill(lastName);
        await this.DOB.fill(DOB);
        await this.Email_ID.fill(Email_ID);
        await this.Mobile_no.fill(Mobile_no);
        await this.page.check(consent);
        await this.page.click(submit_button);
    }
}
