import {
  DEFAULT_SHAREPOINT_DOCUMENT_HOSTS,
  extractSharePointMarkdownLink,
  filenameFromSharePointHref,
  isSharePointFileLink,
  repairSharePointMarkdownHref,
} from '../sharePointLinks';

const EXAMPLE_HREF =
  'https://coverseal-my.sharepoint.com/personal/l_voumard_coverseal_com/_layouts/15/Doc.aspx?sourcedoc=%7BC603BA82-9B56-4A99-98BC-35ED34F7DE4D%7D&file=OpenRouter%20-%20r%C3%B4le%20cl%C3%A9%20pour%20l%27%C3%A9quipe%20IT%20(version%202)%20-%202026-12-03.pptx&action=edit&mobileredirect=true';

const EXAMPLE_MARKDOWN = `[voir le detail](${EXAMPLE_HREF})`;

describe('sharePointLinks', () => {
  it('detects the Coverseal Doc.aspx example including parentheses in file=', () => {
    expect(isSharePointFileLink(EXAMPLE_HREF)).toBe(true);
    expect(filenameFromSharePointHref(EXAMPLE_HREF)).toBe(
      "OpenRouter - rôle clé pour l'équipe IT (version 2) - 2026-12-03.pptx",
    );
  });

  it('extracts the markdown link without truncating at (version 2)', () => {
    const extracted = extractSharePointMarkdownLink(EXAMPLE_MARKDOWN);
    expect(extracted).not.toBeNull();
    expect(extracted?.label).toBe('voir le detail');
    expect(extracted?.href).toBe(EXAMPLE_HREF);
    expect(extracted?.href).toContain('%7BC603BA82');
    expect(extracted?.href).toContain('(version%202)');
  });

  it('uses default Coverseal hosts', () => {
    expect(DEFAULT_SHAREPOINT_DOCUMENT_HOSTS).toEqual([
      'coverseal-my.sharepoint.com',
      'coverseal.sharepoint.com',
    ]);
    expect(
      isSharePointFileLink('https://other-tenant.sharepoint.com/sites/x/Shared%20Documents/a.pdf'),
    ).toBe(false);
    expect(
      isSharePointFileLink('https://other-tenant.sharepoint.com/sites/x/Shared%20Documents/a.pdf', [
        'other-tenant.sharepoint.com',
      ]),
    ).toBe(true);
  });

  it('rejects non-file SharePoint URLs', () => {
    expect(
      isSharePointFileLink('https://coverseal.sharepoint.com/sites/Team/SitePages/Home.aspx'),
    ).toBe(false);
  });

  it('accepts direct file paths with extensions', () => {
    const href = 'https://coverseal.sharepoint.com/sites/IT/Shared%20Documents/report.xlsx';
    expect(isSharePointFileLink(href)).toBe(true);
    expect(filenameFromSharePointHref(href)).toBe('report.xlsx');
  });

  it('repairs a truncated file= destination when trailing text remains', () => {
    const truncated =
      'https://coverseal-my.sharepoint.com/_layouts/15/Doc.aspx?file=Report%20(version%202';
    const repaired = repairSharePointMarkdownHref(truncated, ')%20-%20final.pptx&action=edit');
    expect(repaired).toContain('(version%202)%20-%20final.pptx');
    expect(filenameFromSharePointHref(repaired)).toBe('Report (version 2) - final.pptx');
  });
});
