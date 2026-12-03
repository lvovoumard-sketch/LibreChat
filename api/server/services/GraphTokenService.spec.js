/**
 * @jest-environment node
 */

jest.mock('@librechat/data-schemas', () => ({
  logger: { error: jest.fn(), debug: jest.fn(), warn: jest.fn(), info: jest.fn() },
}));

describe('GraphTokenService', () => {
  const ORIGINAL_ENV = { ...process.env };

  beforeEach(() => {
    jest.resetModules();
    process.env = { ...ORIGINAL_ENV };
    process.env.OPENID_ISSUER = 'https://login.microsoftonline.com/tenant-guid/v2.0';
    process.env.OPENID_CLIENT_ID = 'client-id';
    process.env.OPENID_CLIENT_SECRET = 'client-secret';
    global.fetch = jest.fn();
  });

  afterEach(() => {
    process.env = ORIGINAL_ENV;
    jest.restoreAllMocks();
  });

  it('derives the Entra tenant from OPENID_ISSUER', () => {
    const { __internals } = require('./GraphTokenService');
    expect(__internals.tenantFromOpenIdIssuer()).toBe('tenant-guid');
  });

  it('exchanges the OpenID assertion via OBO and caches Graph tokens in memory', async () => {
    global.fetch.mockResolvedValue({
      ok: true,
      json: async () => ({
        access_token: 'graph-token',
        token_type: 'Bearer',
        expires_in: 3600,
        scope: 'https://graph.microsoft.com/.default',
      }),
    });

    const { getGraphApiToken, __internals } = require('./GraphTokenService');
    __internals.graphTokenMemoryCache.clear();

    const user = { openidId: 'oid-1', id: 'user-1' };
    const first = await getGraphApiToken(
      user,
      'api-audience-access-token',
      'https://graph.microsoft.com/.default',
    );
    expect(first.access_token).toBe('graph-token');
    expect(global.fetch).toHaveBeenCalledTimes(1);

    const body = global.fetch.mock.calls[0][1].body.toString();
    expect(body).toContain('grant_type=' + encodeURIComponent('urn:ietf:params:oauth:grant-type:jwt-bearer'));
    expect(body).toContain('requested_token_use=on_behalf_of');
    expect(body).toContain('assertion=api-audience-access-token');
    expect(body).toContain(encodeURIComponent('https://graph.microsoft.com/.default'));

    const second = await getGraphApiToken(
      user,
      'api-audience-access-token',
      'https://graph.microsoft.com/.default',
    );
    expect(second.access_token).toBe('graph-token');
    expect(global.fetch).toHaveBeenCalledTimes(1);
  });

  it('surfaces Entra error_description when OBO is refused', async () => {
    global.fetch.mockResolvedValue({
      ok: false,
      status: 400,
      json: async () => ({
        error: 'invalid_grant',
        error_description:
          'AADSTS65001: The user or administrator has not consented to use the application.',
      }),
    });

    const { getGraphApiToken, GraphOboError, __internals } = require('./GraphTokenService');
    __internals.graphTokenMemoryCache.clear();

    await expect(
      getGraphApiToken(
        { openidId: 'oid-2' },
        'api-audience-access-token',
        'https://graph.microsoft.com/.default',
      ),
    ).rejects.toMatchObject({
      name: 'GraphOboError',
      error: 'invalid_grant',
      error_description: expect.stringContaining('AADSTS65001'),
    });
    expect(GraphOboError).toBeDefined();
  });
});
