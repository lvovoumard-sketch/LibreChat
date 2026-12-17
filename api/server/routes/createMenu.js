const express = require('express');
const { PrincipalType } = require('librechat-data-provider');
const { requireJwtAuth } = require('~/server/middleware');
const { serializeCreateMenuItem } = require('~/server/services/CreateMenu/validate');
const db = require('~/models');

const router = express.Router();

router.use(requireJwtAuth);

/**
 * GET /api/create-menu
 * Returns only items visible to the authenticated user, sorted by ordre.
 */
router.get('/', async (req, res) => {
  try {
    const userId = req.user.id ?? req.user._id?.toString();
    if (!userId) {
      return res.status(401).json({ error: 'Unauthorized' });
    }

    const principals = await db.getUserPrincipals({
      userId,
      role: req.user.role,
      idOnTheSource: req.user.idOnTheSource ?? null,
    });

    const userGroupIds = principals
      .filter((p) => p.principalType === PrincipalType.GROUP && p.principalId != null)
      .map((p) => String(p.principalId));

    const items = await db.listVisibleCreateMenuItems(userGroupIds);
    return res.status(200).json({
      items: items.map((item) => serializeCreateMenuItem(item)),
    });
  } catch (error) {
    return res.status(500).json({ error: error.message || 'Failed to load create menu' });
  }
});

module.exports = router;
