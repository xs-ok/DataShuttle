import { build } from "esbuild";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import zlib from "node:zlib";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const pkg = JSON.parse(fs.readFileSync(path.join(root, "package.json"), "utf8"));
const version = pkg.version;
const addonName = "DataShuttleWps";
const distRoot = path.join(root, "dist");
const addonDirName = `${addonName}_${version}`;
const addonDir = path.join(distRoot, addonDirName);

function copyDir(src, dest) {
  fs.mkdirSync(dest, { recursive: true });
  for (const entry of fs.readdirSync(src, { withFileTypes: true })) {
    const from = path.join(src, entry.name);
    const to = path.join(dest, entry.name);
    if (entry.isDirectory()) copyDir(from, to);
    else fs.copyFileSync(from, to);
  }
}

fs.rmSync(distRoot, { recursive: true, force: true });
fs.mkdirSync(addonDir, { recursive: true });
copyDir(path.join(root, "static"), addonDir);
fs.mkdirSync(path.join(addonDir, "js"), { recursive: true });

const options = {
  bundle: true,
  minify: false,
  sourcemap: false,
  target: ["chrome80", "es2018"],
  logLevel: "warning",
  legalComments: "inline"
};
await build({
  ...options,
  entryPoints: [path.join(root, "src", "ribbon", "ribbon.js")],
  outfile: path.join(addonDir, "js", "ribbon.js"),
  format: "iife"
});
await build({
  ...options,
  entryPoints: [path.join(root, "src", "ui", "taskpane.js")],
  outfile: path.join(addonDir, "ui", "taskpane.js"),
  format: "iife"
});
await build({
  ...options,
  entryPoints: [path.join(root, "src", "ui", "table-config.js")],
  outfile: path.join(addonDir, "ui", "table-config.js"),
  format: "iife"
});

const publishXml = `<jsplugins>
  <jsplugin name="${addonName}" type="wps" url="${addonDirName}" version="${version}" enable="enable_dev" install="null" customDomain=""/>
</jsplugins>
`;
fs.writeFileSync(path.join(distRoot, "publish.xml"), publishXml, "utf8");

const installTemplate = fs.readFileSync(path.join(root, "installer", "install.ps1"), "utf8");
const installScript = installTemplate
  .replaceAll("__ADDON_NAME__", addonName)
  .replaceAll("__VERSION__", version)
  .replaceAll("__ADDON_DIR__", addonDirName);
fs.writeFileSync(path.join(distRoot, "install.ps1"), "\uFEFF" + installScript.replace(/^\uFEFF/, ""), "utf8");
fs.writeFileSync(path.join(distRoot, "Install.cmd"),
  "@echo off\r\nsetlocal\r\npowershell.exe -NoProfile -ExecutionPolicy Bypass -File \"%~dp0install.ps1\"\r\necho.\r\npause\r\n", "ascii");
fs.copyFileSync(path.join(root, "installer", "README-WPS.md"), path.join(distRoot, "README-WPS.md"));
copyDir(path.join(root, "samples"), path.join(distRoot, "samples"));

// Also make a portable ZIP with a single top-level folder so it is safe to extract anywhere.
const zipPath = path.join(distRoot, `DataShuttle-WPS-Windows-v${version}.zip`);
const zipEntries = [];
function addDirToZip(dir, prefix) {
  for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name);
    if (full === zipPath) continue;
    const name = prefix + entry.name;
    if (entry.isDirectory()) {
      zipEntries.push({ name: name + "/", data: Buffer.alloc(0), dir: true });
      addDirToZip(full, name + "/");
    } else {
      zipEntries.push({ name, data: fs.readFileSync(full), dir: false });
    }
  }
}
for (const file of ["publish.xml", "install.ps1", "Install.cmd", "README-WPS.md"]) {
  zipEntries.push({ name: file, data: fs.readFileSync(path.join(distRoot, file)), dir: false });
}
addDirToZip(addonDir, addonDirName + "/");
addDirToZip(path.join(distRoot, "samples"), "samples/");

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1));
  }
  return (c ^ 0xffffffff) >>> 0;
}
function writeZip(file, entries) {
  const chunks = [];
  const central = [];
  let offset = 0;
  const now = new Date();
  const dosTime = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() >>> 1) & 31);
  const dosDate = (((now.getFullYear() - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (now.getDate() & 31);
  for (const entry of entries) {
    const name = Buffer.from(entry.name, "utf8");
    const raw = entry.data;
    const deflated = entry.dir ? Buffer.alloc(0) : zlib.deflateRawSync(raw, { level: 9 });
    const useDeflate = !entry.dir && deflated.length < raw.length;
    const data = useDeflate ? deflated : raw;
    const crc = entry.dir ? 0 : crc32(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(useDeflate ? 8 : 0, 8);
    local.writeUInt16LE(dosTime, 10);
    local.writeUInt16LE(dosDate, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28);
    chunks.push(local, name, data);
    const cd = Buffer.alloc(46);
    cd.writeUInt32LE(0x02014b50, 0);
    cd.writeUInt16LE(0x031e, 4);
    cd.writeUInt16LE(20, 6);
    cd.writeUInt16LE(0x0800, 8);
    cd.writeUInt16LE(useDeflate ? 8 : 0, 10);
    cd.writeUInt16LE(dosTime, 12);
    cd.writeUInt16LE(dosDate, 14);
    cd.writeUInt32LE(crc, 16);
    cd.writeUInt32LE(data.length, 20);
    cd.writeUInt32LE(raw.length, 24);
    cd.writeUInt16LE(name.length, 28);
    cd.writeUInt16LE(0, 30);
    cd.writeUInt16LE(0, 32);
    cd.writeUInt16LE(0, 34);
    cd.writeUInt16LE(0, 36);
    cd.writeUInt32LE(entry.dir ? 0x10 : 0x20, 38);
    cd.writeUInt32LE(offset, 42);
    central.push(cd, name);
    offset += local.length + name.length + data.length;
  }
  const centralBuf = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0);
  end.writeUInt16LE(0, 4);
  end.writeUInt16LE(0, 6);
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(centralBuf.length, 12);
  end.writeUInt32LE(offset, 16);
  end.writeUInt16LE(0, 20);
  fs.writeFileSync(file, Buffer.concat([...chunks, centralBuf, end]));
}
writeZip(zipPath, zipEntries);

console.log(`WPS add-in built: ${addonDir}`);
console.log(`Portable package: ${zipPath}`);
