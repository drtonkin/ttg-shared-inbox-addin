// Fill these in once, per the README setup steps. Nothing else in this project needs editing.
const APP_CONFIG = {
  // Azure AD App registration (Azure Portal > App registrations > New registration)
  clientId: "REPLACE-WITH-AZURE-AD-APP-CLIENT-ID",
  tenantId: "REPLACE-WITH-YOUR-MICROSOFT-365-TENANT-ID",

  // The SharePoint site both of you already have access to, and the path
  // to the JSON file that holds everyone's notes (created automatically on first save).
  // Find the site ID via Graph Explorer: GET /sites/{your-tenant}.sharepoint.com:/sites/{site-name}
  siteId: "REPLACE-WITH-SHAREPOINT-SITE-ID",
  filePath: "SharedInboxNotes/notes.json",
};
