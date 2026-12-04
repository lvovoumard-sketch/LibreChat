import {
  classifyDocumentEdit,
  collectFinishedTools,
  isDocumentEditTool,
  textLinksDisplayedFile,
  toolNameWithoutMcpSuffix,
} from './editRefresh';

const OPEN = {
  url: 'https://coverseal.sharepoint.com/sites/team/Shared%20Documents/budget.xlsx',
  filename: 'budget.xlsx',
  driveId: 'drive-open',
  itemId: 'item-open',
};

describe('document edit tool names', () => {
  it('strips the MCP server suffix before matching', () => {
    expect(toolNameWithoutMcpSuffix('modifier_excel_mcp_sharepoint')).toBe('modifier_excel');
    expect(isDocumentEditTool('modifier_excel_mcp_sharepoint')).toBe(true);
    expect(isDocumentEditTool('annuler_excel_mcp_office')).toBe(true);
    expect(isDocumentEditTool('modifier_presentation_mcp_office')).toBe(true);
    expect(isDocumentEditTool('annuler_modification_mcp_srv')).toBe(true);
    expect(isDocumentEditTool('ajouter_ligne')).toBe(true);
    expect(isDocumentEditTool('ecrire_cellule_mcp_excel')).toBe(true);
    expect(isDocumentEditTool('lire_excel_mcp_excel')).toBe(false);
    expect(isDocumentEditTool('search_mcp_office')).toBe(false);
  });
});

describe('collectFinishedTools', () => {
  it('reads a finished tool nested in a subagent transcript', () => {
    const tools = collectFinishedTools([
      {
        content: [
          {
            type: 'tool_call',
            tool_call: {
              id: 'parent',
              name: 'task',
              output: 'delegated',
              subagent_content: [
                {
                  type: 'tool_call',
                  tool_call: {
                    id: 'child-1',
                    name: 'modifier_excel_mcp_excel',
                    output: '{"webUrl":"https://coverseal.sharepoint.com/sites/team/other.xlsx"}',
                  },
                },
                {
                  type: 'tool',
                  status: 'running',
                  toolCallId: 'still-running',
                  name: 'modifier_excel',
                  output: '',
                },
              ],
            },
          },
        ],
      },
    ]);

    expect(tools.map((tool) => tool.id)).toEqual(['parent', 'child-1']);
    expect(classifyDocumentEdit(tools[1].name, tools[1].output, OPEN).kind).toBe('other');
  });
});

describe('classifyDocumentEdit', () => {
  it('reloads when the result points at the open file or names none', () => {
    expect(classifyDocumentEdit('modifier_excel', 'saved', OPEN)).toEqual({ kind: 'reload' });
    expect(
      classifyDocumentEdit('modifier_excel', `drive:${OPEN.driveId}:${OPEN.itemId}`, OPEN),
    ).toEqual({ kind: 'reload' });
    expect(classifyDocumentEdit('modifier_excel', 'fichier=budget.xlsx', OPEN)).toEqual({
      kind: 'reload',
    });
    expect(classifyDocumentEdit('modifier_excel', undefined, OPEN)).toEqual({ kind: 'ignore' });
  });

  it('does not reload when webUrl or fichier names another file', () => {
    expect(
      classifyDocumentEdit(
        'annuler_modification',
        JSON.stringify({
          lien_ouvrir: 'https://coverseal.sharepoint.com/sites/team/notes.docx',
        }),
        OPEN,
      ),
    ).toEqual({
      kind: 'other',
      url: 'https://coverseal.sharepoint.com/sites/team/notes.docx',
      filename: 'https://coverseal.sharepoint.com/sites/team/notes.docx',
    });
    expect(classifyDocumentEdit('ajouter_ligne', 'fichier=autre.xlsx', OPEN)).toEqual({
      kind: 'other',
      url: undefined,
      filename: 'autre.xlsx',
    });
    expect(classifyDocumentEdit('modifier_excel', 'drive:drive-other:item-other', OPEN)).toEqual({
      kind: 'other',
      url: undefined,
      filename: 'fichier',
    });
  });
});

describe('textLinksDisplayedFile', () => {
  it('matches a final reply link to the open SharePoint file', () => {
    const text = `Voici le classeur [budget](${OPEN.url}?web=1)`;
    expect(textLinksDisplayedFile(text, OPEN.url)).toBe(true);
    expect(
      textLinksDisplayedFile(
        '[autre](https://coverseal.sharepoint.com/sites/team/autre.xlsx)',
        OPEN.url,
      ),
    ).toBe(false);
  });
});
