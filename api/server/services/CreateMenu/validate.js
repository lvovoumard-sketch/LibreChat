const { isValidObjectId } = require('mongoose');

const CREATE_MENU_ITEM_TYPES = ['lien', 'agent', 'prompt'];
const HTTP_URL_RE = /^https?:\/\/[^\s]+$/i;

/**
 * @param {unknown} body
 * @param {{ requireAll?: boolean }} [options]
 * @returns {{ ok: true, value: object } | { ok: false, error: string }}
 */
function validateCreateMenuPayload(body, options = {}) {
  const requireAll = options.requireAll === true;
  if (body == null || typeof body !== 'object' || Array.isArray(body)) {
    return { ok: false, error: 'Invalid body' };
  }

  /** @type {Record<string, unknown>} */
  const value = {};

  if (requireAll || body.label !== undefined) {
    if (typeof body.label !== 'string' || body.label.trim().length === 0) {
      return { ok: false, error: 'label is required' };
    }
    value.label = body.label.trim();
  }

  if (body.description !== undefined) {
    if (body.description != null && typeof body.description !== 'string') {
      return { ok: false, error: 'description must be a string' };
    }
    value.description = typeof body.description === 'string' ? body.description.trim() : '';
  }

  if (body.icon !== undefined) {
    if (body.icon != null && typeof body.icon !== 'string') {
      return { ok: false, error: 'icon must be a string' };
    }
    value.icon = typeof body.icon === 'string' ? body.icon.trim() : '';
  }

  if (requireAll || body.type !== undefined) {
    if (!CREATE_MENU_ITEM_TYPES.includes(body.type)) {
      return { ok: false, error: 'type must be lien, agent, or prompt' };
    }
    value.type = body.type;
  }

  if (requireAll || body.cible !== undefined) {
    if (typeof body.cible !== 'string' || body.cible.trim().length === 0) {
      return { ok: false, error: 'cible is required' };
    }
    value.cible = body.cible.trim();
  }

  if (body.nouvelOnglet !== undefined) {
    value.nouvelOnglet = Boolean(body.nouvelOnglet);
  }

  if (body.ordre !== undefined) {
    if (typeof body.ordre !== 'number' || !Number.isFinite(body.ordre)) {
      return { ok: false, error: 'ordre must be a number' };
    }
    value.ordre = body.ordre;
  }

  if (body.actif !== undefined) {
    value.actif = Boolean(body.actif);
  }

  if (body.pourTous !== undefined) {
    value.pourTous = Boolean(body.pourTous);
  }

  if (body.groupes !== undefined) {
    if (!Array.isArray(body.groupes)) {
      return { ok: false, error: 'groupes must be an array' };
    }
    for (const id of body.groupes) {
      if (typeof id !== 'string' || !isValidObjectId(id)) {
        return { ok: false, error: 'groupes must contain valid group ids' };
      }
    }
    value.groupes = [...new Set(body.groupes)];
  }

  const type = /** @type {string|undefined} */ (value.type ?? body.type);
  const cible = /** @type {string|undefined} */ (value.cible ?? body.cible);

  if (type && cible) {
    if (type === 'lien' && !HTTP_URL_RE.test(cible)) {
      return { ok: false, error: 'cible must be an http(s) URL for type lien' };
    }
    if (type === 'agent' && cible.trim().length === 0) {
      return { ok: false, error: 'cible must be an agent id for type agent' };
    }
    if (type === 'prompt' && cible.trim().length === 0) {
      return { ok: false, error: 'cible must be prompt text for type prompt' };
    }
  }

  return { ok: true, value };
}

/**
 * @param {string[]} groupIds
 * @param {(id: string) => Promise<object|null>} findGroupById
 * @returns {Promise<{ ok: true, ids: string[] } | { ok: false, error: string }>}
 */
async function assertGroupsExist(groupIds, findGroupById) {
  if (!groupIds?.length) {
    return { ok: true, ids: [] };
  }
  const existing = [];
  for (const id of groupIds) {
    const group = await findGroupById(id);
    if (!group) {
      return { ok: false, error: `Unknown group: ${id}` };
    }
    existing.push(id);
  }
  return { ok: true, ids: existing };
}

/**
 * @param {string} agentId
 * @param {(params: object) => Promise<object|null>} getAgent
 * @returns {Promise<{ ok: true } | { ok: false, error: string }>}
 */
async function assertAgentExists(agentId, getAgent) {
  const agent = await getAgent({ id: agentId });
  if (!agent) {
    return { ok: false, error: `Unknown agent: ${agentId}` };
  }
  return { ok: true };
}

/**
 * Serialize a create-menu item for API responses. Drops deleted groups silently.
 * @param {object} item
 * @param {Map<string, object>} [groupMap]
 */
function serializeCreateMenuItem(item, groupMap) {
  const groupes = Array.isArray(item.groupes) ? item.groupes.map((g) => String(g)) : [];
  const knownGroupes = groupMap ? groupes.filter((id) => groupMap.has(id)) : groupes;

  return {
    id: String(item._id ?? item.id),
    label: item.label,
    description: item.description ?? '',
    icon: item.icon ?? '',
    type: item.type,
    cible: item.cible,
    nouvelOnglet: item.nouvelOnglet === true,
    ordre: typeof item.ordre === 'number' ? item.ordre : 0,
    actif: item.actif === true,
    pourTous: item.pourTous === true,
    groupes: knownGroupes,
    createdBy: item.createdBy ? String(item.createdBy) : null,
    createdAt: item.createdAt ?? null,
    updatedAt: item.updatedAt ?? null,
  };
}

module.exports = {
  validateCreateMenuPayload,
  assertGroupsExist,
  assertAgentExists,
  serializeCreateMenuItem,
  HTTP_URL_RE,
};
