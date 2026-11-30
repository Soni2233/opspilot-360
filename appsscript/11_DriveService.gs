/**
 * @fileoverview Google Drive Workspace Manager (uses https://www.googleapis.com/auth/drive required by GAS DriveApp).
 * Creates folder structure and securely stores uploaded completion proofs & CSV exports.
 */

const DriveService = (function () {
  function ensureDriveFolders(ss, context) {
    const target = SettingsService.resolveSpreadsheet(ss);
    if (context && context.actorContext) {
      const actor = SecurityService.getVerifiedActor(Object.assign({ spreadsheet: target }, context.actorContext));
      SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Provision Drive Workspace', target);
    }

    const props = PropertiesService.getScriptProperties();
    let rootId = SettingsService.getSetting('DRIVE_ROOT_FOLDER_ID', target) || props.getProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID);
    let rootFolder = null;

    if (rootId) {
      try {
        rootFolder = DriveApp.getFolderById(rootId);
      } catch (err) {
        rootFolder = null;
      }
    }

    if (!rootFolder) {
      rootFolder = DriveApp.createFolder('OpsPilot 360 - Allo Innoware Operations');
      rootId = rootFolder.getId();
      SettingsService.setSetting('DRIVE_ROOT_FOLDER_ID', rootId, target);
      props.setProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID, rootId);
    }

    const proofsFolder = getOrCreateChildFolder(rootFolder, '01 - Task Completion Proofs');
    const docsFolder = getOrCreateChildFolder(rootFolder, '02 - SOPs & Documentation');
    const exportsFolder = getOrCreateChildFolder(rootFolder, '03 - Pending Reports & Exports');

    props.setProperty(CONFIG.PROP_KEYS.DRIVE_PROOFS_FOLDER_ID, proofsFolder.getId());
    props.setProperty(CONFIG.PROP_KEYS.DRIVE_DOCS_FOLDER_ID, docsFolder.getId());
    props.setProperty(CONFIG.PROP_KEYS.DRIVE_EXPORTS_FOLDER_ID, exportsFolder.getId());

    return {
      ok: true,
      rootFolderId: rootId,
      rootUrl: rootFolder.getUrl(),
      proofsFolderId: proofsFolder.getId(),
      docsFolderId: docsFolder.getId(),
      exportsFolderId: exportsFolder.getId()
    };
  }

  function getOrCreateChildFolder(parentFolder, childName) {
    const iter = parentFolder.getFoldersByName(childName);
    if (iter.hasNext()) {
      return iter.next();
    }
    return parentFolder.createFolder(childName);
  }

  function saveProofAttachment(taskId, cycleId, fileObj, ss) {
    if (!fileObj || !fileObj.name || !fileObj.base64) {
      throw SecurityService.createPublicError('INVALID_FILE', 'Uploaded proof file payload is incomplete.');
    }

    const rawName = String(fileObj.name).replace(/[^A-Za-z0-9._\- ]/g, '_').trim();
    const parts = rawName.split('.');
    const ext = parts.length > 1 ? parts[parts.length - 1].toLowerCase() : '';
    if (CONFIG.ALLOWED_PROOF_EXTENSIONS.indexOf(ext) === -1) {
      throw SecurityService.createPublicError(
        'UNSUPPORTED_FILE_TYPE',
        'File type .' + ext + ' is not permitted. Allowed: ' + CONFIG.ALLOWED_PROOF_EXTENSIONS.join(', ')
      );
    }

    const bytes = Utilities.base64Decode(fileObj.base64);
    if (bytes.length > CONFIG.MAX_UPLOAD_BYTES) {
      throw SecurityService.createPublicError('FILE_TOO_LARGE', 'Proof file exceeds maximum 5 MB limit.');
    }

    const folders = ensureDriveFolders(ss);
    const proofsFolder = DriveApp.getFolderById(folders.proofsFolderId);
    const taskFolder = getOrCreateChildFolder(proofsFolder, taskId);
    const safeFileName = cycleId + '_' + rawName;
    const blob = Utilities.newBlob(bytes, fileObj.mimeType || 'application/octet-stream', safeFileName);
    const saved = taskFolder.createFile(blob);

    return {
      fileId: saved.getId(),
      fileUrl: saved.getUrl(),
      fileName: saved.getName()
    };
  }

  return {
    ensureDriveFolders: ensureDriveFolders,
    saveProofAttachment: saveProofAttachment
  };
})();
