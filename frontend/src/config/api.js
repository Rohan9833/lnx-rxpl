// Central frontend backend configuration.
// Set VITE_API_BASE_URL in frontend/.env.local to switch backend environments.
// The value should be the backend origin only (no trailing slash, /api, or /uploads).
export const API_BASE_URL = (
  import.meta.env.VITE_API_BASE_URL || "https://rxpllnx.digilateral.com"
).replace(/\\/$/, "");

export const API_URL = `${API_BASE_URL}/api`;
export const UPLOADS_URL = `${API_BASE_URL}/uploads`;
