import 'dotenv/config';

if (!process.env.BASE_URL) {
    throw new Error('BASE_URL is not set. Add it to the .env file in the project root.');
}

export const config = {
    baseURL: process.env.BASE_URL,
};
