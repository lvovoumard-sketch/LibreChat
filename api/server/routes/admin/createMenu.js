const express = require('express');
const { SystemCapabilities } = require('@librechat/data-schemas');
const { requireCapability } = require('~/server/middleware/roles/capabilities');
const { requireJwtAuth } = require('~/server/middleware');
const {
  validateCreateMenuPayload,
  assertGroupsExist,
  assertAgentExists,
  serializeCreateMenuItem,
} = require('~/server/services/CreateMenu/validate');
const db = require('~/models');

const router = express.Router();
const requireAdminAccess = requireCapability(SystemCapabilities.ACCESS_ADMIN);

router.use(requireJwtAuth, requireAdminAccess);

async function buildGroupMap(groupIds) {
  const map = new Map();
  for (const id of groupIds) {
    const group = await db.findGroupById(id);
    if (group) {
      map.set(String(group._id), group);
    }
  }
  return map;
}

async function serializeAdminItem(item) {
  const groupIds = Array.isArray(item.groupes) ? item.groupes.map((g) => String(g)) : [];
  const groupMap = await buildGroupMap(groupIds);
  const serialized = serializeCreateMenuItem(item, groupMap);
  serialized.groupDetails = groupIds
    .map((id) => groupMap.get(id))
    .filter(Boolean)
    .map((g) => ({
      id: String(g._id),
      name: g.name,
      source: g.source,
    }));
  return serialized;
}

/** GET /api/admin/create-menu — all items (admin). */
router.get('/', async (_req, res) => {
  try {
    const items = await db.listAllCreateMenuItems();
    const serialized = [];
    for (const item of items) {
      serialized.push(await serializeAdminItem(item));
    }
    return res.status(200).json({ items: serialized });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to list create menu items' });
  }
});

/**
 * GET /api/admin/create-menu/groups — groups for the picker (Entra first).
 * Query: ?search=
 */
router.get('/groups', async (req, res) => {
  try {
    const search = typeof req.query.search === 'string' ? req.query.search.trim() : undefined;
    const groups = await db.listGroups({
      search: search || undefined,
      limit: 200,
      offset: 0,
    });
    const sorted = [...groups].sort((a, b) => {
      const aEntra = a.source === 'entra' ? 0 : 1;
      const bEntra = b.source === 'entra' ? 0 : 1;
      if (aEntra !== bEntra) {
        return aEntra - bEntra;
      }
      return String(a.name || '').localeCompare(String(b.name || ''), undefined, {
        sensitivity: 'base',
      });
    });
    return res.status(200).json({
      groups: sorted.map((g) => ({
        id: String(g._id),
        name: g.name,
        source: g.source,
        description: g.description ?? '',
      })),
    });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to list groups' });
  }
});

/** POST /api/admin/create-menu/reorder — body: { orderedIds: string[] } */
router.post('/reorder', async (req, res) => {
  try {
    const orderedIds = req.body?.orderedIds;
    if (!Array.isArray(orderedIds) || orderedIds.some((id) => typeof id !== 'string')) {
      return res.status(400).json({ error: 'orderedIds must be an array of ids' });
    }
    const items = await db.reorderCreateMenuItems(orderedIds);
    const serialized = [];
    for (const item of items) {
      serialized.push(await serializeAdminItem(item));
    }
    return res.status(200).json({ items: serialized });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to reorder items' });
  }
});

/** POST /api/admin/create-menu */
router.post('/', async (req, res) => {
  try {
    const parsed = validateCreateMenuPayload(req.body, { requireAll: true });
    if (!parsed.ok) {
      return res.status(400).json({ error: parsed.error });
    }
    const data = parsed.value;

    if (Array.isArray(data.groupes)) {
      const groupsCheck = await assertGroupsExist(data.groupes, db.findGroupById);
      if (!groupsCheck.ok) {
        return res.status(400).json({ error: groupsCheck.error });
      }
    }

    if (data.type === 'agent') {
      const agentCheck = await assertAgentExists(data.cible, db.getAgent);
      if (!agentCheck.ok) {
        return res.status(400).json({ error: agentCheck.error });
      }
    }

    const userId = req.user.id ?? req.user._id?.toString();
    const created = await db.createCreateMenuItem({
      ...data,
      createdBy: userId,
    });
    return res.status(201).json({ item: await serializeAdminItem(created) });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to create item' });
  }
});

/** PATCH /api/admin/create-menu/:id */
router.patch('/:id', async (req, res) => {
  try {
    const existing = await db.findCreateMenuItemById(req.params.id);
    if (!existing) {
      return res.status(404).json({ error: 'Not found' });
    }

    const parsed = validateCreateMenuPayload(req.body, { requireAll: false });
    if (!parsed.ok) {
      return res.status(400).json({ error: parsed.error });
    }
    const data = parsed.value;
    const nextType = data.type ?? existing.type;
    const nextCible = data.cible ?? existing.cible;

    if (nextType === 'lien') {
      const { HTTP_URL_RE } = require('~/server/services/CreateMenu/validate');
      if (!HTTP_URL_RE.test(String(nextCible))) {
        return res.status(400).json({ error: 'cible must be an http(s) URL for type lien' });
      }
    }

    if (Array.isArray(data.groupes)) {
      const groupsCheck = await assertGroupsExist(data.groupes, db.findGroupById);
      if (!groupsCheck.ok) {
        return res.status(400).json({ error: groupsCheck.error });
      }
    }

    if (nextType === 'agent') {
      const agentCheck = await assertAgentExists(String(nextCible), db.getAgent);
      if (!agentCheck.ok) {
        return res.status(400).json({ error: agentCheck.error });
      }
    }

    const updated = await db.updateCreateMenuItem(req.params.id, data);
    if (!updated) {
      return res.status(404).json({ error: 'Not found' });
    }
    return res.status(200).json({ item: await serializeAdminItem(updated) });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to update item' });
  }
});

/** DELETE /api/admin/create-menu/:id */
router.delete('/:id', async (req, res) => {
  try {
    const deleted = await db.deleteCreateMenuItem(req.params.id);
    if (!deleted) {
      return res.status(404).json({ error: 'Not found' });
    }
    return res.status(200).json({ ok: true, id: req.params.id });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to delete item' });
  }
});

module.exports = router;
