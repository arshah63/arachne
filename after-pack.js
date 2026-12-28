// Runs during `npm run dist`, before the app is signed. Electron ships its own text (file pickers, error pages) in
// about 55 languages, roughly 40 MB on a Mac. Arachne is in English, so only English is kept.
// electron-builder's electronLanguages setting does this on Windows and Linux, but on a Mac it misses the copies inside
// Electron's framework, which are the big ones.
const fs = require('fs'), path = require('path');
module.exports = async ({ electronPlatformName, appOutDir, packager }) => {
  if (electronPlatformName !== 'darwin') return;
  const dir = path.join(appOutDir, packager.appInfo.productFilename + '.app', 'Contents', 'Frameworks', 'Electron Framework.framework', 'Versions', 'A', 'Resources');
  if (!fs.existsSync(path.join(dir, 'en.lproj', 'locale.pak'))) return; // laid out differently: leave it all alone, since the app needs one language to start
  for (const f of fs.readdirSync(dir)) if (f.endsWith('.lproj') && f !== 'en.lproj') fs.rmSync(path.join(dir, f), { recursive: true });
};
