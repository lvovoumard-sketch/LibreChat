import { isCreateMenuItemVisible } from './createMenuVisibility';

describe('isCreateMenuItemVisible', () => {
  const groups = new Set(['g-it', 'g-marketing']);

  it('hides inactive items even when pourTous', () => {
    expect(isCreateMenuItemVisible({ actif: false, pourTous: true, groupes: [] }, groups)).toBe(
      false,
    );
  });

  it('shows actif + pourTous to everyone', () => {
    expect(isCreateMenuItemVisible({ actif: true, pourTous: true, groupes: [] }, new Set())).toBe(
      true,
    );
  });

  it('shows actif item when user belongs to one of the groupes', () => {
    expect(
      isCreateMenuItemVisible(
        { actif: true, pourTous: false, groupes: ['g-other', 'g-it'] },
        groups,
      ),
    ).toBe(true);
  });

  it('hides actif item when user belongs to none of the groupes', () => {
    expect(
      isCreateMenuItemVisible({ actif: true, pourTous: false, groupes: ['g-finance'] }, groups),
    ).toBe(false);
  });

  it('hides when groupes is empty and pourTous is false (default deny)', () => {
    expect(isCreateMenuItemVisible({ actif: true, pourTous: false, groupes: [] }, groups)).toBe(
      false,
    );
    expect(isCreateMenuItemVisible({ actif: true, pourTous: false, groupes: null }, groups)).toBe(
      false,
    );
  });

  it('accepts group ids as objects with toString', () => {
    expect(
      isCreateMenuItemVisible(
        { actif: true, pourTous: false, groupes: [{ toString: () => 'g-it' }] },
        groups,
      ),
    ).toBe(true);
  });
});
