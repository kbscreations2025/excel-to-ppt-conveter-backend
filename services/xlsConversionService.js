const { execFile } = require('child_process');
const fs = require('fs');
const path = require('path');
const { v4: uuidv4 } = require('uuid');
const { UPLOADS_DIR, safeDeleteDir } = require('../utils/fileUtils');

const CONVERT_TIMEOUT_MS = 30000;
const SOFFICE_BINARY = process.env.SOFFICE_BINARY || 'soffice';
const EXCEL_COM_SCRIPT = path.join(__dirname, '..', 'scripts', 'convertXlsToXlsx.ps1');

/**
 * Attempts conversion via headless LibreOffice (`soffice --convert-to xlsx`)
 * - cross-platform and Docker-friendly, what the production deployment uses.
 * Each call runs against its own scratch profile directory
 * (`-env:UserInstallation=...`) so concurrent requests don't collide over
 * LibreOffice's shared user-profile lock. Resolves `null` if `soffice` isn't
 * on PATH or the conversion otherwise fails/times out.
 */
function convertViaLibreOffice(xlsPath) {
  return new Promise((resolve) => {
    const workDir = path.join(UPLOADS_DIR, `libreoffice-${uuidv4()}`);
    const profileDir = path.join(workDir, 'profile');
    fs.mkdirSync(profileDir, { recursive: true });

    const args = [
      '--headless',
      '--norestore',
      `-env:UserInstallation=file://${profileDir.replace(/\\/g, '/')}`,
      '--convert-to', 'xlsx',
      '--outdir', workDir,
      xlsPath,
    ];

    execFile(SOFFICE_BINARY, args, { timeout: CONVERT_TIMEOUT_MS }, (err) => {
      if (err) {
        safeDeleteDir(workDir);
        resolve(null);
        return;
      }

      const expectedName = `${path.basename(xlsPath, path.extname(xlsPath))}.xlsx`;
      const xlsxPath = path.join(workDir, expectedName);
      if (!fs.existsSync(xlsxPath)) {
        safeDeleteDir(workDir);
        resolve(null);
        return;
      }

      resolve({ xlsxPath, workDir });
    });
  });
}

/**
 * Attempts conversion via a local Microsoft Excel installation over COM
 * automation (Windows + Office only) - the fallback for dev machines that
 * have Office but not LibreOffice installed. Resolves `null` on any
 * non-Windows host or COM failure/timeout.
 */
function convertViaExcelCom(xlsPath) {
  return new Promise((resolve) => {
    if (process.platform !== 'win32') {
      resolve(null);
      return;
    }

    const workDir = path.join(UPLOADS_DIR, `excelcom-${uuidv4()}`);
    fs.mkdirSync(workDir, { recursive: true });
    const xlsxPath = path.join(workDir, 'converted.xlsx');

    const args = [
      '-NoProfile',
      '-NonInteractive',
      '-ExecutionPolicy', 'Bypass',
      '-File', EXCEL_COM_SCRIPT,
      '-InputPath', xlsPath,
      '-OutputPath', xlsxPath,
    ];

    execFile('powershell.exe', args, { timeout: CONVERT_TIMEOUT_MS }, (err) => {
      if (err || !fs.existsSync(xlsxPath)) {
        safeDeleteDir(workDir);
        resolve(null);
        return;
      }
      resolve({ xlsxPath, workDir });
    });
  });
}

/**
 * Best-effort conversion of a legacy .xls file to .xlsx - tried via headless
 * LibreOffice first (cross-platform, what the Docker deployment uses), then
 * via a local Microsoft Excel install if that's unavailable (e.g. a Windows
 * dev machine with Office but no LibreOffice). This is what makes
 * excelImageService's zip/XML-based photo extraction possible for .xls
 * uploads, since embedded pictures aren't readable from the raw .xls binary
 * format directly.
 *
 * Resolves `{ xlsxPath, workDir }` on success, or `null` if neither path is
 * available on this host - callers must treat `null` as "no embedded images
 * available from this file" and fall back gracefully, never as a hard
 * error. `workDir` must be removed by the caller once it's done reading
 * `xlsxPath`.
 */
async function convertXlsToXlsxIfPossible(xlsPath) {
  const viaLibreOffice = await convertViaLibreOffice(xlsPath);
  if (viaLibreOffice) return viaLibreOffice;

  return convertViaExcelCom(xlsPath);
}

module.exports = { convertXlsToXlsxIfPossible };
