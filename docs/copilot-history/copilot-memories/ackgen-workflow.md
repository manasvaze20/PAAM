- AckGen spec uses data/FullFormACKGEN_Non_Individual_AOP-(49A).xlsx as input.
- Final document details in that workbook come from Proof of identity_1 and Proof of address_1; RA proof columns use Proof of identity and Proof of address.
- AckGen flow should capture Acknowledgement_Number and save Downloaded_PDF_Path back into the Excel output rows.

- LLP rows require Reg_no to be filled during the manual applicant-details flow in AckGen-Fullform49ANonIndividual.spec.js; otherwise the app stays on fullFormSave.html and never reaches payment/acknowledgement.
