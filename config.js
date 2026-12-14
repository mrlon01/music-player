// Cloud Music settings.
// 1. Register a free app in Microsoft Entra / Azure (see README.md).
// 2. Paste its "Application (client) ID" below.
window.PLAYER_CONFIG = {
  clientId: "c1ccc2bc-573d-475e-9302-cfab2af5eaf1",

  // "common" lets both personal Microsoft accounts and work/school accounts sign in.
  authority: "https://login.microsoftonline.com/common",

  // Folder that holds your music: a path like "Music" or "Media/Songs",
  // or a OneDrive share link to the folder (https://1drv.ms/f/...).
  // Leave blank to use OneDrive's built-in "Music" folder.
  // You can also change this later from the app's Settings menu.
  musicFolder: "",
};
