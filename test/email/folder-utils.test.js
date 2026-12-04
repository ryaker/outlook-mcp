const {
  WELL_KNOWN_FOLDERS,
  resolveFolderPath,
  getFolderIdByName,
  findSegmentFolderId
} = require('../../email/folder-utils');
const { callGraphAPI, callGraphAPIPaginated } = require('../../utils/graph-api');

jest.mock('../../utils/graph-api');

describe('resolveFolderPath', () => {
  const mockAccessToken = 'dummy_access_token';

  beforeEach(() => {
    callGraphAPI.mockClear();
    callGraphAPIPaginated.mockClear();
    // Mock console.error to avoid cluttering test output
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    console.error.mockRestore();
  });

  describe('well-known folders', () => {
    test('should return inbox endpoint when no folder name is provided', async () => {
      const result = await resolveFolderPath(mockAccessToken, null);
      expect(result).toBe(WELL_KNOWN_FOLDERS['inbox']);
      expect(callGraphAPI).not.toHaveBeenCalled();
    });

    test('should return inbox endpoint when undefined folder name is provided', async () => {
      const result = await resolveFolderPath(mockAccessToken, undefined);
      expect(result).toBe(WELL_KNOWN_FOLDERS['inbox']);
      expect(callGraphAPI).not.toHaveBeenCalled();
    });

    test('should return inbox endpoint when empty string is provided', async () => {
      const result = await resolveFolderPath(mockAccessToken, '');
      expect(result).toBe(WELL_KNOWN_FOLDERS['inbox']);
      expect(callGraphAPI).not.toHaveBeenCalled();
    });

    test('should return correct endpoint for well-known folders', async () => {
      const result = await resolveFolderPath(mockAccessToken, 'drafts');
      expect(result).toBe(WELL_KNOWN_FOLDERS['drafts']);
      expect(callGraphAPI).not.toHaveBeenCalled();
    });

    test('should handle case-insensitive well-known folder names', async () => {
      const result1 = await resolveFolderPath(mockAccessToken, 'INBOX');
      const result2 = await resolveFolderPath(mockAccessToken, 'Drafts');
      const result3 = await resolveFolderPath(mockAccessToken, 'SENT');

      expect(result1).toBe(WELL_KNOWN_FOLDERS['inbox']);
      expect(result2).toBe(WELL_KNOWN_FOLDERS['drafts']);
      expect(result3).toBe(WELL_KNOWN_FOLDERS['sent']);
      expect(callGraphAPI).not.toHaveBeenCalled();
    });
  });

  describe('custom folders', () => {
    test('should resolve custom folder by ID when found', async () => {
      const customFolderId = 'custom-folder-id-123';
      const customFolderName = 'MyCustomFolder';

      callGraphAPI.mockResolvedValueOnce({
        value: [{ id: customFolderId, displayName: customFolderName }]
      });

      const result = await resolveFolderPath(mockAccessToken, customFolderName);

      expect(result).toBe(`me/mailFolders/${customFolderId}/messages`);
      expect(callGraphAPI).toHaveBeenCalledWith(
        mockAccessToken,
        'GET',
        'me/mailFolders',
        null,
        { $filter: `displayName eq '${customFolderName}'` }
      );
    });

    test('should try case-insensitive search when exact match fails', async () => {
      const customFolderId = 'custom-folder-id-456';
      const customFolderName = 'ProjectAlpha';

      // First call returns empty (exact match fails)
      callGraphAPI.mockResolvedValueOnce({ value: [] });

      // Paged listing returns the case-insensitive match
      callGraphAPIPaginated.mockResolvedValueOnce({
        value: [
          { id: 'other-id', displayName: 'OtherFolder' },
          { id: customFolderId, displayName: 'projectalpha' }
        ]
      });

      const result = await resolveFolderPath(mockAccessToken, customFolderName);

      expect(result).toBe(`me/mailFolders/${customFolderId}/messages`);
      expect(callGraphAPI).toHaveBeenCalledTimes(1);
      expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
    });

    test('should throw when custom folder is not found', async () => {
      const nonExistentFolder = 'NonExistentFolder';

      // First call returns empty (exact match fails)
      callGraphAPI.mockResolvedValueOnce({ value: [] });

      // Paged listing has no match
      callGraphAPIPaginated.mockResolvedValueOnce({
        value: [
          { id: 'id1', displayName: 'Folder1' },
          { id: 'id2', displayName: 'Folder2' }
        ]
      });

      await expect(resolveFolderPath(mockAccessToken, nonExistentFolder))
        .rejects.toThrow(/not found/);
      expect(callGraphAPI).toHaveBeenCalledTimes(1);
      expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
    });

    test('should propagate the API error when the folder lookup fails', async () => {
      const customFolderName = 'CustomFolder';

      callGraphAPI.mockRejectedValueOnce(new Error('API Error'));

      // "not found" is reserved for a completed lookup with no match;
      // a failed Graph call must surface its own error.
      await expect(resolveFolderPath(mockAccessToken, customFolderName))
        .rejects.toThrow('API Error');
      expect(callGraphAPI).toHaveBeenCalledTimes(1);
    });
  });

  describe('slash paths', () => {
    test('should resolve nested folders by walking childFolders segment by segment', async () => {
      const vendorsId = 'vendors-folder-id';
      const slangId = 'slang-folder-id';

      // Segment 1: exact match for Vendors at the root
      callGraphAPI.mockResolvedValueOnce({
        value: [{ id: vendorsId, displayName: 'Vendors' }]
      });
      // Segment 2: exact match for Slang under Vendors
      callGraphAPI.mockResolvedValueOnce({
        value: [{ id: slangId, displayName: 'Slang' }]
      });

      const result = await getFolderIdByName(mockAccessToken, 'Vendors/Slang');

      expect(result).toBe(slangId);
      expect(callGraphAPI).toHaveBeenCalledTimes(2);
      expect(callGraphAPI).toHaveBeenNthCalledWith(
        1,
        mockAccessToken,
        'GET',
        'me/mailFolders',
        null,
        { $filter: "displayName eq 'Vendors'" }
      );
      expect(callGraphAPI).toHaveBeenNthCalledWith(
        2,
        mockAccessToken,
        'GET',
        `me/mailFolders/${vendorsId}/childFolders`,
        null,
        { $filter: "displayName eq 'Slang'" }
      );
      expect(callGraphAPIPaginated).not.toHaveBeenCalled();
    });

    test('should return null when a mid-path segment is not found', async () => {
      const vendorsId = 'vendors-folder-id';

      // Segment 1: exact match for Vendors at the root
      callGraphAPI.mockResolvedValueOnce({
        value: [{ id: vendorsId, displayName: 'Vendors' }]
      });
      // Segment 2: exact match misses, paged listing has no Slang
      callGraphAPI.mockResolvedValueOnce({ value: [] });
      callGraphAPIPaginated.mockResolvedValueOnce({
        value: [{ id: 'other-id', displayName: 'OtherVendor' }]
      });

      const result = await getFolderIdByName(mockAccessToken, 'Vendors/Slang');

      expect(result).toBeNull();
      expect(callGraphAPI).toHaveBeenCalledTimes(2);
      expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
    });
  });
});

describe('getFolderIdByName', () => {
  const mockAccessToken = 'dummy_access_token';

  beforeEach(() => {
    callGraphAPI.mockClear();
    callGraphAPIPaginated.mockClear();
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    console.error.mockRestore();
  });

  test('should return folder ID when exact match is found', async () => {
    const folderId = 'folder-id-123';
    const folderName = 'TestFolder';

    callGraphAPI.mockResolvedValueOnce({
      value: [{ id: folderId, displayName: folderName }]
    });

    const result = await getFolderIdByName(mockAccessToken, folderName);

    expect(result).toBe(folderId);
    expect(callGraphAPI).toHaveBeenCalledWith(
      mockAccessToken,
      'GET',
      'me/mailFolders',
      null,
      { $filter: `displayName eq '${folderName}'` }
    );
  });

  test('should return folder ID when case-insensitive match is found', async () => {
    const folderId = 'folder-id-456';
    const folderName = 'TestFolder';

    // First call returns empty (exact match fails)
    callGraphAPI.mockResolvedValueOnce({ value: [] });

    // Paged listing returns the case-insensitive match
    callGraphAPIPaginated.mockResolvedValueOnce({
      value: [
        { id: folderId, displayName: 'testfolder' }
      ]
    });

    const result = await getFolderIdByName(mockAccessToken, folderName);

    expect(result).toBe(folderId);
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
  });

  test('should return null when folder is not found', async () => {
    const folderName = 'NonExistentFolder';

    // First call returns empty
    callGraphAPI.mockResolvedValueOnce({ value: [] });

    // Paged listing has no match
    callGraphAPIPaginated.mockResolvedValueOnce({
      value: [
        { id: 'id1', displayName: 'OtherFolder' }
      ]
    });

    const result = await getFolderIdByName(mockAccessToken, folderName);

    expect(result).toBeNull();
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
  });

  test('should propagate the API error when the lookup fails', async () => {
    const folderName = 'TestFolder';

    callGraphAPI.mockRejectedValueOnce(new Error('API Error'));

    // A failed Graph call rejects with the original error; null is only
    // returned when the lookup completes and finds no match.
    await expect(getFolderIdByName(mockAccessToken, folderName))
      .rejects.toThrow('API Error');
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(callGraphAPIPaginated).not.toHaveBeenCalled();
  });
});

describe('findSegmentFolderId', () => {
  const mockAccessToken = 'dummy_access_token';

  beforeEach(() => {
    callGraphAPI.mockClear();
    callGraphAPIPaginated.mockClear();
    jest.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    console.error.mockRestore();
  });

  test('should treat a slashed name as one literal segment, not a path', async () => {
    callGraphAPI.mockResolvedValueOnce({ value: [] });
    callGraphAPIPaginated.mockResolvedValueOnce({ value: [] });

    const result = await findSegmentFolderId(mockAccessToken, 'me/mailFolders', 'Vendors/Slang');

    expect(result).toBeNull();
    // One literal lookup against the given path; no slash walking
    expect(callGraphAPI).toHaveBeenCalledTimes(1);
    expect(callGraphAPI).toHaveBeenCalledWith(
      mockAccessToken,
      'GET',
      'me/mailFolders',
      null,
      { $filter: "displayName eq 'Vendors/Slang'" }
    );
    expect(callGraphAPIPaginated).toHaveBeenCalledTimes(1);
  });
});
