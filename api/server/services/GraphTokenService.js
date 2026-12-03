const { logger } = require('@librechat/data-schemas');

function getUserLogId(user) {
  return user?._id?.toString?.() || user?.id || user?.openidId || 'unknown';
}

/** Drop Graph tokens from memory 5 minutes before Entra expiry. */
const GRAPH_TOKEN_EXPIRY_BUFFER_MS = 5 * 60 * 1000;

/**
 * In-process Graph OBO token cache. Never Redis/DB — tokens stay in this process only.
 * Keyed by OpenID subject + requested scopes.
 * @type {Map<string, { access_token: string, token_type: string, expires_in: number, expires_at: number, scope: string }>}
 */
const graphTokenMemoryCache = new Map();

/** @type {Map<string, Promise<object>>} */
const inFlightGraphExchanges = new Map();

class GraphOboError extends Error {
  /**
   * @param {string} message
   * @param {{ error?: string, error_description?: string, status?: number, code?: string }} [details]
   */
  constructor(message, details = {}) {
    super(message);
    this.name = 'GraphOboError';
    this.error = details.error;
    this.error_description = details.error_description;
    this.status = details.status;
    this.code = details.code;
  }
}

/**
 * Tenant GUID/name from OPENID_ISSUER (e.g. https://login.microsoftonline.com/{tenant}/v2.0).
 * @returns {string}
 */
function tenantFromOpenIdIssuer() {
  const issuer = process.env.OPENID_ISSUER?.trim();
  if (!issuer) {
    throw new GraphOboError('OPENID_ISSUER is not configured', { code: 'misconfigured' });
  }
  let url;
  try {
    url = new URL(issuer);
  } catch {
    throw new GraphOboError('OPENID_ISSUER is not a valid URL', { code: 'misconfigured' });
  }
  const segments = url.pathname.split('/').filter(Boolean);
  const tenant = segments[0];
  if (!tenant) {
    throw new GraphOboError('Could not derive Entra tenant from OPENID_ISSUER', {
      code: 'misconfigured',
    });
  }
  return tenant;
}

function buildMemoryCacheKey(user, scopes) {
  const subject = user?.openidId || user?.id || user?._id?.toString?.() || 'unknown';
  return `${subject}\x1f${scopes}`;
}

function readUsableCachedToken(cacheKey) {
  const cached = graphTokenMemoryCache.get(cacheKey);
  if (!cached?.access_token || !cached.expires_at) {
    return null;
  }
  if (cached.expires_at <= Date.now() + GRAPH_TOKEN_EXPIRY_BUFFER_MS) {
    graphTokenMemoryCache.delete(cacheKey);
    return null;
  }
  return cached;
}

/**
 * On-Behalf-Of exchange: LibreChat API-audience access token → Graph (or SharePoint) token.
 * POST login.microsoftonline.com/{tenant}/oauth2/v2.0/token
 *
 * @param {string} assertion OpenID access token (audience = LibreChat API scope)
 * @param {string} scopes Downstream scopes (e.g. https://graph.microsoft.com/.default)
 */
async function exchangeGraphTokenOnBehalfOf(assertion, scopes) {
  const clientId = process.env.OPENID_CLIENT_ID?.trim();
  const clientSecret = process.env.OPENID_CLIENT_SECRET?.trim();
  if (!clientId || !clientSecret) {
    throw new GraphOboError('OPENID_CLIENT_ID / OPENID_CLIENT_SECRET are required for Graph OBO', {
      code: 'misconfigured',
    });
  }

  const tenant = tenantFromOpenIdIssuer();
  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
    client_id: clientId,
    client_secret: clientSecret,
    assertion,
    scope: scopes,
    requested_token_use: 'on_behalf_of',
  });

  const response = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' },
    body,
  });

  let payload = {};
  try {
    payload = await response.json();
  } catch {
    payload = {};
  }

  if (!response.ok || !payload.access_token) {
    let description = `Graph OBO failed (${response.status})`;
    if (typeof payload.error_description === 'string' && payload.error_description.trim()) {
      description = payload.error_description.trim();
    } else if (typeof payload.error === 'string') {
      description = payload.error;
    }
    throw new GraphOboError(description, {
      error: payload.error,
      error_description: payload.error_description || description,
      status: response.status,
      code: 'obo_rejected',
    });
  }

  let expiresIn = 3600;
  if (typeof payload.expires_in === 'number' && payload.expires_in > 0) {
    expiresIn = payload.expires_in;
  } else {
    const parsed = Number.parseInt(String(payload.expires_in || ''), 10);
    if (Number.isFinite(parsed) && parsed > 0) {
      expiresIn = parsed;
    }
  }

  return {
    access_token: payload.access_token,
    token_type: payload.token_type || 'Bearer',
    expires_in: expiresIn,
    expires_at: Date.now() + expiresIn * 1000,
    scope: payload.scope || scopes,
  };
}

/**
 * Get a Microsoft Graph (or SharePoint) access token via OBO.
 * The LibreChat OpenID access token is NOT a Graph token — it must be exchanged.
 *
 * @param {Object} user User with openidId
 * @param {string} accessToken Federated OpenID access token (API audience)
 * @param {string} scopes Downstream scopes
 * @param {boolean} [fromCache=true]
 * @returns {Promise<{ access_token: string, token_type: string, expires_in: number, expires_at: number, scope: string }>}
 */
async function getGraphApiToken(user, accessToken, scopes, fromCache = true) {
  if (!accessToken) {
    throw new GraphOboError('Access token is required for Graph OBO exchange', {
      code: 'missing_assertion',
      status: 401,
    });
  }
  if (!scopes) {
    throw new GraphOboError('Graph API scopes are required', {
      code: 'missing_scopes',
      status: 400,
    });
  }

  const userLogId = getUserLogId(user);
  const cacheKey = buildMemoryCacheKey(user, scopes);

  if (fromCache) {
    const cached = readUsableCachedToken(cacheKey);
    if (cached) {
      logger.debug(`[GraphTokenService] Memory cache hit for user ${userLogId}`);
      return cached;
    }
    const inFlight = inFlightGraphExchanges.get(cacheKey);
    if (inFlight) {
      return inFlight;
    }
  }

  logger.debug(
    `[GraphTokenService] OBO exchange for user ${userLogId} (scopes configured, token not logged)`,
  );

  const exchangePromise = (async () => {
    const tokenResponse = await exchangeGraphTokenOnBehalfOf(accessToken, scopes);
    if (fromCache) {
      graphTokenMemoryCache.set(cacheKey, tokenResponse);
    }
    return tokenResponse;
  })();

  if (fromCache) {
    inFlightGraphExchanges.set(cacheKey, exchangePromise);
    exchangePromise
      .finally(() => {
        if (inFlightGraphExchanges.get(cacheKey) === exchangePromise) {
          inFlightGraphExchanges.delete(cacheKey);
        }
      })
      .catch(() => {
        /* Caller receives the rejection; avoid unhandled rejection on cleanup. */
      });
  }

  try {
    return await exchangePromise;
  } catch (error) {
    if (error instanceof GraphOboError) {
      logger.warn(
        `[GraphTokenService] OBO failed for user ${userLogId}: ${error.error || error.code || 'error'}`,
      );
      throw error;
    }
    logger.warn(`[GraphTokenService] OBO failed for user ${userLogId}`);
    throw new GraphOboError(error instanceof Error ? error.message : 'Graph OBO failed', {
      code: 'obo_failed',
      status: 500,
    });
  }
}

module.exports = {
  getGraphApiToken,
  GraphOboError,
  __internals: {
    tenantFromOpenIdIssuer,
    buildMemoryCacheKey,
    GRAPH_TOKEN_EXPIRY_BUFFER_MS,
    graphTokenMemoryCache,
    exchangeGraphTokenOnBehalfOf,
  },
};
