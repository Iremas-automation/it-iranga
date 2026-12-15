// Programos nustatymai. Užpildykite po Entra ID programos registracijos (žr. README.md).
// Kol clientId tuščias, programa veikia DEMO režimu su duomenimis iš demo-data.json
// ir judėjimus saugo tik šio naršyklės lange.
window.APP_CONFIG = {
  clientId: "955626f5-0891-44ce-8dd9-598be9f79321",                  // Entra ID -> App registrations -> Application (client) ID
  tenantId: "f300c84f-87f0-4d9e-8284-1e36dbe06fbe",                  // Directory (tenant) ID
  siteHost: "achemosgrupelt.sharepoint.com", // SharePoint adresas be https://
  sitePath: "/sites/IremasITapskaita",   // SharePoint svetainės kelias
  equipmentList: "IT_turtas",
  movementsList: "Judejimai",
  licensesList: "Licencijos",          // licencijų ir sertifikatų sąrašas
  itStorageName: "IT sandėlis"        // kas įrašoma kaip „Atsakingas“, kai įranga grąžinama į IT
};
