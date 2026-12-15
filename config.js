// Programos nustatymai. Užpildykite po Entra ID programos registracijos (žr. README.md).
// Kol clientId tuščias, programa veikia DEMO režimu su duomenimis iš demo-data.json
// ir judėjimus saugo tik šio naršyklės lange.
window.APP_CONFIG = {
  clientId: "",                       // Entra ID -> App registrations -> Application (client) ID
  tenantId: "",                       // Directory (tenant) ID
  siteHost: "achemosgrupelt.sharepoint.com", // SharePoint adresas be https://
  sitePath: "/sites/IremasITapskaita",   // SharePoint svetainės kelias
  equipmentList: "IT_turtas",
  movementsList: "Judejimai",
  licensesList: "Licencijos",          // licencijų ir sertifikatų sąrašas
  itStorageName: "IT sandėlis"        // kas įrašoma kaip „Atsakingas“, kai įranga grąžinama į IT
};
