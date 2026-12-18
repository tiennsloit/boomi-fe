// Values shared across the custom UI that would otherwise be duplicated at
// several call sites. Keep this module side-effect free — no DOM access — so
// it stays safe to import from anywhere.

// Boomi platform account user. Shows up as the createdBy / modifiedBy author
// on the component XML the UI sends to (and expects back from) the Platform
// API.
export const BOOMI_USER_EMAIL = "";
