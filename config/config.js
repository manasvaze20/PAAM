import path from 'path';
import dotenv from 'dotenv';

// Common settings for every module (Fullform, MCA and Assisted) come from config/.env
// (copy config/.env.example to config/.env and adjust the values).
// Variables already set in the shell take precedence over the file.
dotenv.config({ path: path.join(process.cwd(), 'config', '.env'), quiet: true });

/** Returns the value of an environment variable, or throws a clear error when it is missing. */
export function requireEnv(name, module) {
    const value = process.env[name];
    if (!value) {
        throw new Error(`${name} is not set${module ? ` (needed by ${module})` : ''}. Add it to config/.env (see config/.env.example).`);
    }
    return value;
}

// Each value is checked only when it is used, so a module never fails because of a
// variable that only the other module needs (e.g. an MCA run without BASE_URL).
export const config = {
    // Fullform (PAAM)
    get baseURL() { return requireEnv('BASE_URL', 'Fullform'); },

    // MCA
    get soapUiURL() { return requireEnv('SOAP_UI_URL', 'MCA'); },

    // Assisted (assisted-service portal)
    get assistedURL() { return requireEnv('ASSISTED_URL', 'Assisted'); },
};
