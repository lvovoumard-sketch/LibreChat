import type { GraphFetch, GraphResponseLike } from './oneDrive';
import {
  createOneDriveEmbedPreview,
  didOneDriveEtagChange,
  officeDesktopProtocolUri,
  resolveOneDriveFile,
  shouldUseOfficeEmbedPreview,
} from './oneDrive';

const SAMPLE_URL =
  'https://coverseal-my.sharepoint.com/personal/l_voumard_coverseal_com/_layouts/15/Doc.aspx?sourcedoc=%7BC603BA82-9B56-4A99-98BC-35ED34F7DE4D%7D&file=OpenRouter%20-%20r%C3%B4le%20cl%C3%A9%20pour%20l%27%C3%A9quipe%20IT%20(version%202)%20-%202026-12-03.pptx&action=edit&mobileredirect=true';

const FILE_NAME = "OpenRouter - rôle clé pour l'équipe IT (version 2) - 2026-12-03.pptx";
const SOURCE_GUID = 'C603BA82-9B56-4A99-98BC-35ED34F7DE4D';

function jsonResponse(status: number, body: unknown): GraphResponseLike {
  return {
    status,
    headers: { get: () => null },
    json: async () => body,
    arrayBuffer: async () => new ArrayBuffer(0),
  };
}

function bytesResponse(bytes: Buffer): GraphResponseLike {
  return {
    status: 200,
    headers: {
      get: (name: string) =>
        name.toLowerCase() === 'content-length' ? String(bytes.length) : null,
    },
    json: async () => ({}),
    arrayBuffer: async () => Uint8Array.from(bytes).buffer.slice(0, bytes.length) as ArrayBuffer,
  };
}

describe('resolveOneDriveFile Doc.aspx', () => {
  it('falls back to the site drive when the sharing link misses and matches sourcedoc', async () => {
    const calls: string[] = [];
    const payload = Buffer.from('pptx-bytes');
    const fetchGraph: GraphFetch = async (url) => {
      calls.push(url);
      if (url.includes('/shares/')) {
        return jsonResponse(404, { error: { code: 'itemNotFound' } });
      }
      if (url.includes('/sites/coverseal-my.sharepoint.com:/personal/l_voumard_coverseal_com')) {
        return jsonResponse(200, { id: 'site,1,2' });
      }
      if (url.includes('/sites/site%2C1%2C2/drives')) {
        return jsonResponse(200, { value: [{ id: 'drive-1', name: 'Documents' }] });
      }
      if (url.includes('/drives/drive-1/root/search')) {
        const query = url.match(/search\(q='([^']*)'\)/);
        expect(query).not.toBeNull();
        expect(decodeURIComponent(query?.[1] ?? '')).toBe(FILE_NAME);
        return jsonResponse(200, {
          value: [
            {
              id: 'other-item',
              name: FILE_NAME,
              parentReference: { driveId: 'drive-1' },
              sharepointIds: { listItemUniqueId: 'AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE' },
            },
            {
              id: 'item-1',
              name: FILE_NAME,
              eTag: '"etag-1"',
              size: payload.length,
              parentReference: { driveId: 'drive-1' },
              sharepointIds: { listItemUniqueId: SOURCE_GUID.toLowerCase() },
            },
          ],
        });
      }
      if (url.endsWith('/drives/drive-1/items/item-1/content')) {
        return bytesResponse(payload);
      }
      throw new Error(`unexpected Graph URL ${url}`);
    };

    const resolved = await resolveOneDriveFile({
      url: SAMPLE_URL,
      accessToken: 'graph-token',
      fetchGraph,
    });

    const shareCall = calls.find((url) => url.includes('/shares/'));
    expect(shareCall).toBeDefined();
    const shareId = decodeURIComponent(shareCall?.match(/\/shares\/([^/?]+)/)?.[1] ?? '');
    expect(shareId.startsWith('u!')).toBe(true);
    expect(Buffer.from(shareId.slice(2), 'base64url').toString('utf8')).toBe(SAMPLE_URL);
    expect(
      calls.some((url) =>
        url.includes('/sites/coverseal-my.sharepoint.com:/personal/l_voumard_coverseal_com'),
      ),
    ).toBe(true);
    expect(resolved.item.id).toBe('item-1');
    expect(resolved.bytes.equals(payload)).toBe(true);
    expect(resolved.extension).toBe('pptx');
    expect(calls.at(-1)).toBe(
      'https://graph.microsoft.com/v1.0/drives/drive-1/items/item-1/content',
    );
  });
});

describe('OneDrive Office embed helpers', () => {
  it('chooses embed vs Gotenberg by extension', () => {
    expect(shouldUseOfficeEmbedPreview('pptx')).toBe(true);
    expect(shouldUseOfficeEmbedPreview('pdf')).toBe(true);
    expect(shouldUseOfficeEmbedPreview('csv')).toBe(false);
  });

  it('detects eTag changes for the refresh poll', () => {
    expect(didOneDriveEtagChange('"a"', '"b"')).toBe(true);
    expect(didOneDriveEtagChange('"a"', '"a"')).toBe(false);
    expect(didOneDriveEtagChange(undefined, '"a"')).toBe(false);
  });

  it('builds desktop Office protocol URIs', () => {
    expect(officeDesktopProtocolUri('pptx', 'https://x/a.pptx')).toBe(
      'ms-powerpoint:ofe|u|https://x/a.pptx',
    );
    expect(officeDesktopProtocolUri('docx', 'https://x/a.docx')).toBe(
      'ms-word:ofe|u|https://x/a.docx',
    );
    expect(officeDesktopProtocolUri('xlsx', 'https://x/a.xlsx')).toBe(
      'ms-excel:ofe|u|https://x/a.xlsx',
    );
  });

  it('requests Graph preview and returns getUrl without caching side effects', async () => {
    const calls: Array<{ url: string; method?: string; body?: string }> = [];
    const fetchGraph: GraphFetch = async (url, init) => {
      calls.push({ url, method: init.method, body: init.body });
      if (url.includes('/shares/')) {
        return jsonResponse(200, {
          id: 'item-1',
          name: FILE_NAME,
          eTag: '"etag-1"',
          webUrl: 'https://coverseal-my.sharepoint.com/:p:/r/file.pptx',
          webDavUrl:
            'https://coverseal-my.sharepoint.com/personal/x/Documents/Exports IA/rôle clé (v2).pptx',
          parentReference: { driveId: 'drive-1' },
        });
      }
      if (url.endsWith('/preview') && init.method === 'POST') {
        expect(init.body).toBe('{}');
        return jsonResponse(200, {
          getUrl: 'https://coverseal-my.sharepoint.com/_layouts/15/embed.aspx?uniqueId=abc',
        });
      }
      throw new Error(`unexpected Graph URL ${url}`);
    };

    const embed = await createOneDriveEmbedPreview({
      url: SAMPLE_URL,
      accessToken: 'graph-token',
      fetchGraph,
    });

    expect(embed.getUrl).toContain('embed.aspx');
    expect(embed.driveId).toBe('drive-1');
    expect(embed.itemId).toBe('item-1');
    expect(embed.eTag).toBe('"etag-1"');
    expect(embed.officeProtocolUri).toBe(
      'ms-powerpoint:ofe|u|https://coverseal-my.sharepoint.com/personal/x/Documents/Exports%20IA/r%C3%B4le%20cl%C3%A9%20(v2).pptx',
    );
    expect(calls.some((c) => c.url.endsWith('/preview') && c.method === 'POST')).toBe(true);
  });
});
