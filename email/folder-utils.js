/**
 * Email folder utilities
 */
const { callGraphAPI, callGraphAPIPaginated } = require('../utils/graph-api');

/**
 * Well-known folder names and their endpoints
 */
const WELL_KNOWN_FOLDERS = {
  'inbox': 'me/mailFolders/inbox/messages',
  'drafts': 'me/mailFolders/drafts/messages',
  'sent': 'me/mailFolders/sentItems/messages',
  'deleted': 'me/mailFolders/deletedItems/messages',
  'junk': 'me/mailFolders/junkemail/messages',
  'archive': 'me/mailFolders/archive/messages'
};

/**
 * Escape a value for use inside a Graph $filter string literal
 * @param {string} v - Value to escape
 * @returns {string} - Value with single quotes doubled
 */
function escapeFilterValue(v) {
  return v.replace(/'/g, "''");
}

/**
 * Resolve a folder name to its endpoint path
 * @param {string} accessToken - Access token
 * @param {string} folderName - Folder name to resolve (slash paths supported, e.g. "Vendors/Slang")
 * @returns {Promise<string>} - Resolved endpoint path
 */
async function resolveFolderPath(accessToken, folderName) {

  // Default to inbox if no folder specified
  if (!folderName) {
    return WELL_KNOWN_FOLDERS['inbox'];
  }

  // Check if it's a well-known folder (case-insensitive)
  const lowerFolderName = folderName.toLowerCase();
  if (WELL_KNOWN_FOLDERS[lowerFolderName]) {
    console.error(`Using well-known folder path for "${folderName}"`);
    return WELL_KNOWN_FOLDERS[lowerFolderName];
  }

  const folderId = await getFolderIdByName(accessToken, folderName);
  if (folderId) {
    const path = `me/mailFolders/${folderId}/messages`;
    console.error(`Resolved folder "${folderName}" to path: ${path}`);
    return path;
  }

  // Unknown folder names fail loudly instead of silently reading inbox
  console.error(`Couldn't find folder "${folderName}"`);
  throw new Error(`Folder "${folderName}" not found`);
}

/**
 * Get the ID of a mail folder by its name
 * Slash-separated paths are walked segment by segment through childFolders
 * (e.g. "Vendors/Slang" = Vendors at the root, then Slang under it).
 * @param {string} accessToken - Access token
 * @param {string} folderName - Name of the folder to find (slash path supported)
 * @returns {Promise<string|null>} - Folder ID or null if not found
 */
async function getFolderIdByName(accessToken, folderName) {
  const segments = String(folderName).split('/').map(s => s.trim()).filter(Boolean);
  if (segments.length === 0) {
    return null;
  }

  try {
    let parentId = null;

    for (const segment of segments) {
      const path = parentId
        ? `me/mailFolders/${parentId}/childFolders`
        : 'me/mailFolders';

      // First try an exact match filter
      console.error(`Looking for folder segment "${segment}" under ${path}`);
      const response = await callGraphAPI(
        accessToken,
        'GET',
        path,
        null,
        { $filter: `displayName eq '${escapeFilterValue(segment)}'` }
      );

      if (response.value && response.value.length > 0) {
        parentId = response.value[0].id;
        console.error(`Found folder "${segment}" with ID: ${parentId}`);
        continue;
      }

      // If the exact match fails, page through the whole folder collection
      // and do a case-insensitive comparison locally
      console.error(`No exact match for "${segment}", trying case-insensitive search`);
      const page = await callGraphAPIPaginated(
        accessToken,
        'GET',
        path,
        { $top: 100 }
      );

      const lowerSegment = segment.toLowerCase();
      const matchingFolder = (page.value || []).find(
        folder => folder.displayName.toLowerCase() === lowerSegment
      );

      if (matchingFolder) {
        parentId = matchingFolder.id;
        console.error(`Found case-insensitive match for "${segment}" with ID: ${parentId}`);
        continue;
      }

      console.error(`No folder found matching "${segment}" under ${path}`);
      return null;
    }

    return parentId;
  } catch (error) {
    console.error(`Error finding folder "${folderName}": ${error.message}`);
    return null;
  }
}

module.exports = {
  WELL_KNOWN_FOLDERS,
  resolveFolderPath,
  getFolderIdByName
};
