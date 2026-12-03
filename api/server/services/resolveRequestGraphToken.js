const { isEnabled, getSafeErrorMetadata } = require('@librechat/api');
const { logger } = require('@librechat/data-schemas');
const { getGraphApiToken, GraphOboError } = require('~/server/services/GraphTokenService');
const { refreshOpenIDSession } = require('~/server/services/OpenIDSessionRefresh');
const { OPENID_EXPIRY_BUFFER_SECONDS } = require('@librechat/api');

const REAUTH_MESSAGE = 'Your Microsoft session expired. Sign out and sign in again to reconnect.';

function isOpenIDAccessAssertionExpired(accessToken, expiresAtSeconds) {
  const now = Math.floor(Date.now() / 1000);
  if (typeof expiresAtSeconds === 'number' && Number.isFinite(expiresAtSeconds)) {
    return now >= expiresAtSeconds - OPENID_EXPIRY_BUFFER_SECONDS;
  }
  if (typeof accessToken !== 'string' || accessToken.split('.').length < 3) {
    return false;
  }
  try {
    const payload = JSON.parse(Buffer.from(accessToken.split('.')[1], 'base64url').toString());
    if (typeof payload.exp === 'number') {
      return now >= payload.exp - OPENID_EXPIRY_BUFFER_SECONDS;
    }
  } catch {
    /* opaque / malformed — try OBO; Entra will reject if dead */
  }
  return false;
}

/**
 * Resolve a Graph (or SharePoint) access token for the current authenticated
 * OpenID user via OBO. Throws GraphOboError or returns a typed reauth error object.
 *
 * @param {import('express').Request} req
 * @param {import('express').Response} res
 * @param {string} scopes
 * @returns {Promise<{ ok: true, accessToken: string } | { ok: false, status: number, body: object }>}
 */
async function resolveRequestGraphToken(req, res, scopes) {
  if (!req.user?.openidId || req.user.provider !== 'openid') {
    return {
      ok: false,
      status: 403,
      body: {
        code: 'forbidden',
        message: 'Microsoft Graph access requires Entra ID authentication',
      },
    };
  }

  if (!isEnabled(process.env.OPENID_REUSE_TOKENS)) {
    return {
      ok: false,
      status: 403,
      body: {
        code: 'forbidden',
        message: 'SharePoint integration requires OpenID token reuse to be enabled',
      },
    };
  }

  if (!scopes) {
    return {
      ok: false,
      status: 400,
      body: { code: 'invalid_url', message: 'Graph API scopes are required' },
    };
  }

  let accessToken =
    req.user.federatedTokens?.access_token || req.session?.openidTokens?.accessToken;
  let expiresAtSeconds =
    req.user.federatedTokens?.expires_at || req.session?.openidTokens?.accessTokenExpiresAt;

  if (!accessToken) {
    return {
      ok: false,
      status: 401,
      body: { code: 'reauthenticate', message: REAUTH_MESSAGE },
    };
  }

  if (isOpenIDAccessAssertionExpired(accessToken, expiresAtSeconds)) {
    try {
      const refreshed = await refreshOpenIDSession(req, res, req.user, 'access_token');
      accessToken =
        refreshed?.access_token ||
        req.session?.openidTokens?.accessToken ||
        req.user.federatedTokens?.access_token;
      expiresAtSeconds =
        refreshed?.expires_at ||
        req.session?.openidTokens?.accessTokenExpiresAt ||
        req.user.federatedTokens?.expires_at;
      if (accessToken && req.user.federatedTokens) {
        req.user.federatedTokens.access_token = accessToken;
        if (expiresAtSeconds != null) {
          req.user.federatedTokens.expires_at = expiresAtSeconds;
        }
      }
    } catch (refreshError) {
      logger.warn(
        '[resolveRequestGraphToken] OpenID refresh failed before Graph OBO',
        getSafeErrorMetadata(refreshError),
      );
      return {
        ok: false,
        status: 401,
        body: { code: 'reauthenticate', message: REAUTH_MESSAGE },
      };
    }
    if (!accessToken || isOpenIDAccessAssertionExpired(accessToken, expiresAtSeconds)) {
      return {
        ok: false,
        status: 401,
        body: { code: 'reauthenticate', message: REAUTH_MESSAGE },
      };
    }
  }

  try {
    const tokenResponse = await getGraphApiToken(req.user, accessToken, scopes);
    return { ok: true, accessToken: tokenResponse.access_token };
  } catch (error) {
    if (error instanceof GraphOboError || error?.name === 'GraphOboError') {
      const status = error.status && error.status >= 400 && error.status < 600 ? error.status : 403;
      return {
        ok: false,
        status: status === 401 ? 401 : 403,
        body: {
          code: error.code || 'obo_failed',
          message: error.error_description || error.message || 'Graph OBO exchange failed',
          error: error.error,
          error_description: error.error_description || error.message,
        },
      };
    }
    throw error;
  }
}

module.exports = {
  resolveRequestGraphToken,
  REAUTH_MESSAGE,
  GraphOboError,
};
