import {
  assertSharePointPreviewUrl,
  filenameFromSharePointUrl,
  normalizeListItemUniqueId,
  pickDriveItem,
  resolveDocAspxDriveItem,
  resolveDriveItemFromShareUrl,
  sitePathBeforeLayouts,
  toGraphShareId,
  OneDrivePreviewError,
  type GraphFetch,
  type GraphDriveItem,
} from './onedrivePreview';

const EXAMPLE_HREF =
  'https://coverseal-my.sharepoint.com/personal/l_voumard_coverseal_com/_layouts/15/Doc.aspx?sourcedoc=%7BC603BA82-9B56-4A99-98BC-35ED34F7DE4D%7D&file=OpenRouter%20-%20r%C3%B4le%20cl%C3%A9%20pour%20l%27%C3%A9quipe%20IT%20(version%202)%20-%202026-12-03.pptx&action=edit&mobileredirect=true';

function jsonResponse(status: number, body: unknown): Awaited<ReturnType<GraphFetch>> {
  return {
    ok: status >= 200 && status < 300,
    status,
    headers: { get: () => null },
    json: async () => body,
    arrayBuffer: async () => new ArrayBuffer(0),
    text: async () => JSON.stringify(body),
  };
}

describe('onedrivePreview helpers', () => {
  it('parses the example Doc.aspx URL (parentheses + %7B sourcedoc)', () => {
    const url = assertSharePointPreviewUrl(EXAMPLE_HREF);
    expect(url.hostname).toBe('coverseal-my.sharepoint.com');
    expect(filenameFromSharePointUrl(url)).toBe(
      "OpenRouter - rôle clé pour l'équipe IT (version 2) - 2026-12-03.pptx",
    );
    expect(normalizeListItemUniqueId(url.searchParams.get('sourcedoc'))).toBe(
      'C603BA82-9B56-4A99-98BC-35ED34F7DE4D',
    );
    expect(sitePathBeforeLayouts(url)).toBe('/personal/l_voumard_coverseal_com');
    expect(toGraphShareId(EXAMPLE_HREF).startsWith('u!')).toBe(true);
  });

  it('rejects non-allowlisted hosts', () => {
    expect(() =>
      assertSharePointPreviewUrl('https://evil.sharepoint.com/sites/x/a.pdf', [
        'coverseal-my.sharepoint.com',
      ]),
    ).toThrow(OneDrivePreviewError);
  });
});

describe('resolveDriveItemFromShareUrl (mocked Graph)', () => {
  const matchingItem: GraphDriveItem = {
    id: 'item-1',
    name: "OpenRouter - rôle clé pour l'équipe IT (version 2) - 2026-12-03.pptx",
    eTag: '"etag-1"',
    size: 1024,
    sharepointIds: { listItemUniqueId: 'C603BA82-9B56-4A99-98BC-35ED34F7DE4D' },
    parentReference: { driveId: 'drive-1' },
  };

  it('returns driveItem from /shares when available', async () => {
    const fetchImpl: GraphFetch = async (input) => {
      if (String(input).includes('/shares/')) {
        return jsonResponse(200, matchingItem);
      }
      return jsonResponse(500, { error: 'unexpected' });
    };
    const item = await resolveDriveItemFromShareUrl(EXAMPLE_HREF, 'token', fetchImpl);
    expect(item.id).toBe('item-1');
  });

  it('falls back to Doc.aspx site resolve + search by file + sourcedoc GUID', async () => {
    const fetchImpl: GraphFetch = async (input, init) => {
      const url = String(input);
      if (url.includes('/shares/')) {
        return jsonResponse(404, { error: { code: 'itemNotFound' } });
      }
      if (url.includes('/sites/coverseal-my.sharepoint.com:') && !url.includes('/drive')) {
        return jsonResponse(200, { id: 'site-personal', displayName: 'OneDrive' });
      }
      if (url.includes('/search(q=')) {
        return jsonResponse(200, {
          value: [
            {
              id: 'other',
              name: 'other.pptx',
              sharepointIds: { listItemUniqueId: 'AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE' },
            },
            matchingItem,
          ],
        });
      }
      if (init?.method === 'POST') {
        return jsonResponse(200, { value: [] });
      }
      return jsonResponse(404, {});
    };

    const item = await resolveDocAspxDriveItem(new URL(EXAMPLE_HREF), 'token', fetchImpl);
    expect(item.id).toBe('item-1');
    expect(item.sharepointIds?.listItemUniqueId?.toUpperCase()).toBe(
      'C603BA82-9B56-4A99-98BC-35ED34F7DE4D',
    );
  });

  it('pickDriveItem prefers listItemUniqueId match', () => {
    const picked = pickDriveItem(
      [
        { id: 'a', name: matchingItem.name, sharepointIds: { listItemUniqueId: 'OTHER' } },
        matchingItem,
      ],
      matchingItem.name!,
      'C603BA82-9B56-4A99-98BC-35ED34F7DE4D',
    );
    expect(picked?.id).toBe('item-1');
  });
});
