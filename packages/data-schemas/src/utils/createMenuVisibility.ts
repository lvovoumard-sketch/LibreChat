/**
 * Visibility for create-menu items.
 * Visible when `actif` AND (`pourTous` OR intersection with the user's GROUP principals).
 * Empty `groupes` with `pourTous === false` → visible to nobody.
 */
export type CreateMenuVisibilityFields = {
  actif?: boolean | null;
  pourTous?: boolean | null;
  groupes?: Array<string | { toString(): string } | null | undefined> | null;
};

export function isCreateMenuItemVisible(
  item: CreateMenuVisibilityFields,
  userGroupIds: ReadonlySet<string> | readonly string[],
): boolean {
  if (item.actif !== true) {
    return false;
  }
  if (item.pourTous === true) {
    return true;
  }

  const groupes = item.groupes;
  if (!Array.isArray(groupes) || groupes.length === 0) {
    return false;
  }

  const groupSet: Set<string> =
    userGroupIds instanceof Set
      ? new Set(userGroupIds)
      : new Set(Array.from(userGroupIds, (id: string) => String(id)));

  for (const group of groupes) {
    if (group == null) {
      continue;
    }
    if (groupSet.has(String(group))) {
      return true;
    }
  }
  return false;
}
