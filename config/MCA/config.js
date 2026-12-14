import path from 'path';
import dotenv from 'dotenv';

// MCA settings come from config/MCA/.env (copy .env.example next to this file).
dotenv.config({ path: path.join(process.cwd(), 'config', 'MCA', '.env'), quiet: true });

if (!process.env.SOAP_UI_URL) {
    throw new Error('SOAP_UI_URL is not set. Add it to config/MCA/.env (see config/MCA/.env.example).');
}

export const config = {
    soapUiURL: process.env.SOAP_UI_URL,
};
