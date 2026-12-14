import path from 'path';
import dotenv from 'dotenv';

// Fullform (PAAM) settings come from config/Fullform/.env (copy .env.example next to this file).
dotenv.config({ path: path.join(process.cwd(), 'config', 'Fullform', '.env'), quiet: true });

if (!process.env.BASE_URL) {
    throw new Error('BASE_URL is not set. Add it to config/Fullform/.env (see config/Fullform/.env.example).');
}

export const config = {
    baseURL: process.env.BASE_URL,
};
