import {
  didOneDriveEtagChange,
  directOfficeFileUrl,
  officeDesktopProtocolUri,
  protectSharePointMarkdownLinks,
  sharePointLinksInMarkdown,
  shouldUseOfficeEmbedPreview,
} from './sharepoint';

const SAMPLE_URL =
  'https://coverseal-my.sharepoint.com/personal/l_voumard_coverseal_com/_layouts/15/Doc.aspx?sourcedoc=%7BC603BA82-9B56-4A99-98BC-35ED34F7DE4D%7D&file=OpenRouter%20-%20r%C3%B4le%20cl%C3%A9%20pour%20l%27%C3%A9quipe%20IT%20(version%202)%20-%202026-12-03.pptx&action=edit&mobileredirect=true';

const SAMPLE = `[voir le détail](${SAMPLE_URL})`;

describe('sharePointLinksInMarkdown', () => {
  it('keeps parentheses and %7B in the sample Doc.aspx link', () => {
    const [link] = sharePointLinksInMarkdown(SAMPLE);

    expect(link).toBeDefined();
    expect(link.url).toBe(SAMPLE_URL);
    expect(link.url).toContain('(version%202)');
    expect(link.url).toContain('%7BC603BA82-9B56-4A99-98BC-35ED34F7DE4D%7D');
    expect(link.url.endsWith('mobileredirect=true')).toBe(true);
    expect(link.filename).toBe(
      "OpenRouter - rôle clé pour l'équipe IT (version 2) - 2026-12-03.pptx",
    );
    expect(link.extension).toBe('pptx');
    expect(link.docAspx).toBe(true);
    expect(link.sourcedoc).toBe('C603BA82-9B56-4A99-98BC-35ED34F7DE4D');
  });

  it('ignores other SharePoint hosts and links that are not files', () => {
    const markdown = [
      '[other](https://contoso.sharepoint.com/sites/team/report.pdf)',
      '[folder](https://coverseal.sharepoint.com/sites/team/Shared%20Documents/)',
    ].join('\n');

    expect(sharePointLinksInMarkdown(markdown)).toEqual([]);
  });

  it('accepts a path extension on an allowlisted host', () => {
    const [link] = sharePointLinksInMarkdown(
      '[sheet](https://coverseal.sharepoint.com/sites/team/Shared%20Documents/plan.xlsx)',
    );

    expect(link?.filename).toBe('plan.xlsx');
    expect(link?.extension).toBe('xlsx');
  });
});

describe('protectSharePointMarkdownLinks', () => {
  it('wraps the sample URL so the closing parenthesis stays the link end', () => {
    const protectedMarkdown = protectSharePointMarkdownLinks(SAMPLE);

    expect(protectedMarkdown).toBe(`[voir le détail](<${SAMPLE_URL}>)`);
    expect(sharePointLinksInMarkdown(protectedMarkdown)[0]?.url).toBe(SAMPLE_URL);
  });
});

describe('OneDrive embed helpers', () => {
  it('prefers Office embed for Office/PDF and not for csv', () => {
    expect(shouldUseOfficeEmbedPreview('pptx')).toBe(true);
    expect(shouldUseOfficeEmbedPreview('pdf')).toBe(true);
    expect(shouldUseOfficeEmbedPreview('csv')).toBe(false);
  });

  it('detects eTag changes for refresh', () => {
    expect(didOneDriveEtagChange('"a"', '"b"')).toBe(true);
    expect(didOneDriveEtagChange('"a"', '"a"')).toBe(false);
    expect(didOneDriveEtagChange(null, '"a"')).toBe(false);
  });

  it('builds desktop Office protocol URIs', () => {
    expect(officeDesktopProtocolUri('pptx', 'https://tenant.sharepoint.com/x.pptx')).toBe(
      'ms-powerpoint:ofe|u|https://tenant.sharepoint.com/x.pptx',
    );
    expect(officeDesktopProtocolUri('docx', 'https://tenant.sharepoint.com/x.docx')).toBe(
      'ms-word:ofe|u|https://tenant.sharepoint.com/x.docx',
    );
    expect(officeDesktopProtocolUri('xlsx', 'https://tenant.sharepoint.com/x.xlsx')).toBe(
      'ms-excel:ofe|u|https://tenant.sharepoint.com/x.xlsx',
    );
    expect(officeDesktopProtocolUri('pdf', 'https://tenant.sharepoint.com/x.pdf')).toBeNull();
  });

  it('rebuilds a direct file address from the site and parent path', () => {
    const name = 'rôle clé (v2).xlsx';
    expect(
      directOfficeFileUrl({
        webDavUrl:
          'https://coverseal-my.sharepoint.com/personal/x/Documents/Exports IA/rôle clé (v2).xlsx',
        name,
        parentPath: '/drives/abc/root:/ignored',
        siteUrl: 'https://coverseal-my.sharepoint.com/personal/x',
      }),
    ).toBe(
      'https://coverseal-my.sharepoint.com/personal/x/Documents/Exports IA/rôle clé (v2).xlsx',
    );
    expect(
      directOfficeFileUrl({
        name,
        parentPath: '/drives/abc/root:/Documents/Exports IA',
        siteUrl: 'https://coverseal-my.sharepoint.com/personal/x',
      }),
    ).toBe(
      'https://coverseal-my.sharepoint.com/personal/x/Documents/Exports IA/rôle clé (v2).xlsx',
    );
    expect(
      officeDesktopProtocolUri(
        'xlsx',
        directOfficeFileUrl({
          name,
          parentPath: '/drives/abc/root:/Documents/Exports IA',
          siteUrl: 'https://coverseal-my.sharepoint.com/personal/x/',
        }),
      ),
    ).toBe(
      'ms-excel:ofe|u|https://coverseal-my.sharepoint.com/personal/x/Documents/Exports%20IA/r%C3%B4le%20cl%C3%A9%20(v2).xlsx',
    );
    expect(
      directOfficeFileUrl({
        name,
        parentPath: '',
        siteUrl: 'https://coverseal-my.sharepoint.com/personal/x',
      }),
    ).toBeNull();
  });

  it('encodes spaces and accents in a direct file URL and keeps parentheses', () => {
    const file =
      'https://coverseal-my.sharepoint.com/personal/x/Documents/Exports IA/rôle clé (v2).xlsx';
    expect(officeDesktopProtocolUri('xlsx', file)).toBe(
      'ms-excel:ofe|u|https://coverseal-my.sharepoint.com/personal/x/Documents/Exports%20IA/r%C3%B4le%20cl%C3%A9%20(v2).xlsx',
    );
    expect(officeDesktopProtocolUri('docx', file.replace(/\.xlsx$/, '.docx'))).toContain(
      'ms-word:ofe|u|',
    );
    expect(officeDesktopProtocolUri('pptx', file.replace(/\.xlsx$/, '.pptx'))).toContain(
      'ms-powerpoint:ofe|u|',
    );
  });
});
