import type { GraphFetch, GraphResponseLike } from './oneDrive';
import { resolveOneDriveFile } from './oneDrive';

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
