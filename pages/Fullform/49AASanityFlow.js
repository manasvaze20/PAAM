import {expect,test} from '@playwright/test';
import fs from 'fs';
import path from 'path';
import { config } from '../../config/Fullform/config.js';

export class PANForeign {
    constructor(page) {
        this.page=page;

// Application Tabs
this.NewApplication = page.locator('#newappl');
this.ResumeApplication = page.locator('#resumeappl');

// New Application – Dropdowns
this.PANApplicationType = page.locator('#type');
this.ApplicantCategory = page.locator('#cat_applicant1');

// Applicant Information
this.FirstName = page.locator('#f_name_end');
this.MiddleName = page.locator('#m_name_end');
this.LastName = page.locator('#l_name_end');
this.DateOfBirth = page.locator('#date_of_birth_reg');
this.EmailID = page.locator('#email_id2');
this.MobileNumber = page.locator('#rvContactNo');

// PAN Details
this.CitizenOfIndiaYes = page.locator('#citizenCr1');
this.CitizenOfIndiaNo = page.locator('#citizenCr2');
this.PANNumber = page.locator('#rvPanNum');

// Consent and Language
this.Consent = page.locator('#consent');
this.Language = page.locator('#languageDropdown');

// Buttons
this.Reset = page.locator('#resetForm1');
this.Submit = page.locator('#submitForm');
this.PlayAudio = page.locator('#playAudio');
this.StopAudio = page.locator('#pauseAudio');

    }

async navigate() {
    await this.page.goto(config.baseURL);
}

async Foreigncitizen (data) {


}




}

