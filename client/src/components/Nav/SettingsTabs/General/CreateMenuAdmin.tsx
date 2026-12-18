import { useCallback, useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, Pencil, Plus, Trash2 } from 'lucide-react';
import { Button, Checkbox, Input, Label, OGDialog, OGDialogTemplate } from '@librechat/client';
import type {
  TCreateMenuItem,
  TCreateMenuItemPayload,
  TCreateMenuItemType,
} from 'librechat-data-provider';
import {
  useAdminCreateMenuGroupsQuery,
  useAdminCreateMenuQuery,
  useCreateCreateMenuItemMutation,
  useDeleteCreateMenuItemMutation,
  useReorderCreateMenuItemsMutation,
  useUpdateCreateMenuItemMutation,
} from '~/data-provider';
import { useListAgentsQuery } from '~/data-provider/Agents';
import { useLocalize } from '~/hooks';
import { cn } from '~/utils';

const selectClassName =
  'border-border-medium bg-surface-tertiary text-text-primary w-full rounded-xl border px-3 py-2 text-sm';

const EMPTY_FORM: TCreateMenuItemPayload = {
  label: '',
  description: '',
  icon: '',
  type: 'lien',
  cible: '',
  nouvelOnglet: true,
  // Visible under "+" only when actif; default on so new items appear after save.
  actif: true,
  pourTous: true,
  groupes: [],
};

type FormState = TCreateMenuItemPayload & { id?: string };

export default function CreateMenuAdmin() {
  const localize = useLocalize();
  const { data, isLoading } = useAdminCreateMenuQuery();
  const [groupSearch, setGroupSearch] = useState('');
  const { data: groupsData } = useAdminCreateMenuGroupsQuery(groupSearch || undefined);

  const createMutation = useCreateCreateMenuItemMutation();
  const updateMutation = useUpdateCreateMenuItemMutation();
  const deleteMutation = useDeleteCreateMenuItemMutation();
  const reorderMutation = useReorderCreateMenuItemsMutation();

  const [form, setForm] = useState<FormState | null>(null);
  const [deleteId, setDeleteId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);

  const { data: agentsData } = useListAgentsQuery(undefined, {
    enabled: form?.type === 'agent',
  });

  const items = useMemo(() => data?.items ?? [], [data?.items]);
  const groups = useMemo(() => groupsData?.groups ?? [], [groupsData?.groups]);

  const agentOptions = useMemo(
    () =>
      (agentsData?.data ?? []).map((agent) => ({
        label: agent.name || agent.id,
        value: agent.id,
      })),
    [agentsData?.data],
  );

  const typeOptions = useMemo(
    () => [
      { label: localize('com_ui_create_menu_type_lien'), value: 'lien' },
      { label: localize('com_ui_create_menu_type_agent'), value: 'agent' },
      { label: localize('com_ui_create_menu_type_prompt'), value: 'prompt' },
    ],
    [localize],
  );

  const openCreate = useCallback(() => {
    setError(null);
    setForm({ ...EMPTY_FORM, ordre: items.length });
  }, [items.length]);

  const openEdit = useCallback((item: TCreateMenuItem) => {
    setError(null);
    setForm({
      id: item.id,
      label: item.label,
      description: item.description ?? '',
      icon: item.icon ?? '',
      type: item.type,
      cible: item.cible,
      nouvelOnglet: item.nouvelOnglet === true,
      actif: item.actif,
      pourTous: item.pourTous,
      groupes: item.groupes ?? [],
      ordre: item.ordre,
    });
  }, []);

  const toggleGroup = useCallback((groupId: string) => {
    setForm((prev) => {
      if (!prev) {
        return prev;
      }
      const current = new Set(prev.groupes ?? []);
      if (current.has(groupId)) {
        current.delete(groupId);
      } else {
        current.add(groupId);
      }
      return { ...prev, groupes: [...current] };
    });
  }, []);

  const save = useCallback(async () => {
    if (!form) {
      return;
    }
    setError(null);
    const payload: TCreateMenuItemPayload = {
      label: form.label.trim(),
      description: form.description?.trim() || undefined,
      icon: form.icon?.trim() || undefined,
      type: form.type,
      cible: form.cible.trim(),
      nouvelOnglet: form.type === 'lien' ? Boolean(form.nouvelOnglet) : false,
      actif: Boolean(form.actif),
      pourTous: Boolean(form.pourTous),
      groupes: form.groupes ?? [],
      ordre: form.ordre,
    };
    try {
      if (form.id) {
        await updateMutation.mutateAsync({ id: form.id, payload });
      } else {
        await createMutation.mutateAsync(payload);
      }
      setForm(null);
    } catch (err) {
      const message =
        (err as { response?: { data?: { error?: string } } })?.response?.data?.error ??
        localize('com_ui_error');
      setError(String(message));
    }
  }, [createMutation, form, localize, updateMutation]);

  const move = useCallback(
    async (index: number, direction: -1 | 1) => {
      const next = index + direction;
      if (next < 0 || next >= items.length) {
        return;
      }
      const ordered = items.map((item) => item.id);
      const [removed] = ordered.splice(index, 1);
      ordered.splice(next, 0, removed);
      try {
        await reorderMutation.mutateAsync({ orderedIds: ordered });
      } catch {
        setError(localize('com_ui_error'));
      }
    },
    [items, localize, reorderMutation],
  );

  const confirmDelete = useCallback(async () => {
    if (!deleteId) {
      return;
    }
    try {
      await deleteMutation.mutateAsync(deleteId);
      setDeleteId(null);
      if (form?.id === deleteId) {
        setForm(null);
      }
    } catch {
      setError(localize('com_ui_error'));
    }
  }, [deleteId, deleteMutation, form?.id, localize]);

  return (
    <div className="flex flex-col gap-4">
      <p className="text-text-secondary text-sm">{localize('com_ui_create_menu_admin_help')}</p>
      <p className="text-text-tertiary text-xs">{localize('com_ui_create_menu_admin_sync_note')}</p>

      <div className="flex items-center justify-between gap-2">
        <Label className="font-medium">{localize('com_ui_create_menu_admin_title')}</Label>
        <Button type="button" size="sm" variant="submit" onClick={openCreate}>
          <Plus className="size-4" aria-hidden="true" />
          {localize('com_ui_create_menu_admin_add')}
        </Button>
      </div>

      {error ? <p className="text-alert-error-fill text-sm">{error}</p> : null}

      {isLoading && <p className="text-text-secondary text-sm">{localize('com_ui_loading')}</p>}
      {!isLoading && items.length === 0 && (
        <p className="text-text-secondary text-sm">{localize('com_ui_create_menu_admin_empty')}</p>
      )}
      {!isLoading && items.length > 0 && (
        <ul className="flex flex-col gap-2">
          {items.map((item, index) => (
            <li
              key={item.id}
              className={cn(
                'border-border-light bg-surface-primary flex items-start gap-2 rounded-xl border p-3',
                !item.actif && 'opacity-60',
              )}
            >
              <div className="flex flex-col gap-1">
                <Button
                  type="button"
                  size="icon"
                  variant="ghost"
                  aria-label={localize('com_ui_create_menu_move_up')}
                  disabled={index === 0 || reorderMutation.isLoading}
                  onClick={() => move(index, -1)}
                >
                  <ArrowUp className="size-4" />
                </Button>
                <Button
                  type="button"
                  size="icon"
                  variant="ghost"
                  aria-label={localize('com_ui_create_menu_move_down')}
                  disabled={index === items.length - 1 || reorderMutation.isLoading}
                  onClick={() => move(index, 1)}
                >
                  <ArrowDown className="size-4" />
                </Button>
              </div>
              <div className="min-w-0 flex-1">
                <div className="text-text-primary truncate font-medium">{item.label}</div>
                <div
                  className={cn(
                    'text-xs',
                    item.actif ? 'text-text-secondary' : 'text-amber-600 dark:text-amber-400',
                  )}
                >
                  {localize(
                    `com_ui_create_menu_type_${item.type}` as 'com_ui_create_menu_type_lien',
                  )}
                  {item.actif
                    ? ` · ${localize('com_ui_create_menu_active')}`
                    : ` · ${localize('com_ui_create_menu_inactive')}`}
                  {item.pourTous ? ` · ${localize('com_ui_create_menu_for_all')}` : null}
                </div>
              </div>
              <Button
                type="button"
                size="icon"
                variant="ghost"
                aria-label={localize('com_ui_edit')}
                onClick={() => openEdit(item)}
              >
                <Pencil className="size-4" />
              </Button>
              <Button
                type="button"
                size="icon"
                variant="ghost"
                aria-label={localize('com_ui_delete')}
                onClick={() => setDeleteId(item.id)}
              >
                <Trash2 className="size-4" />
              </Button>
            </li>
          ))}
        </ul>
      )}

      {form ? (
        <div className="border-border-light flex flex-col gap-3 rounded-xl border p-4">
          <Label className="font-medium">
            {form.id
              ? localize('com_ui_create_menu_admin_edit')
              : localize('com_ui_create_menu_admin_add')}
          </Label>

          <div className="flex flex-col gap-1">
            <Label htmlFor="cm-label">{localize('com_ui_create_menu_field_label')}</Label>
            <Input
              id="cm-label"
              value={form.label}
              onChange={(e) => setForm({ ...form, label: e.target.value })}
            />
          </div>

          <div className="flex flex-col gap-1">
            <Label htmlFor="cm-description">
              {localize('com_ui_create_menu_field_description')}
            </Label>
            <Input
              id="cm-description"
              value={form.description ?? ''}
              onChange={(e) => setForm({ ...form, description: e.target.value })}
            />
          </div>

          <div className="flex flex-col gap-1">
            <Label htmlFor="cm-icon">{localize('com_ui_create_menu_field_icon')}</Label>
            <Input
              id="cm-icon"
              value={form.icon ?? ''}
              placeholder="Link"
              onChange={(e) => setForm({ ...form, icon: e.target.value })}
            />
          </div>

          <div className="flex flex-col gap-1">
            <Label htmlFor="cm-type">{localize('com_ui_create_menu_field_type')}</Label>
            <select
              id="cm-type"
              className={selectClassName}
              value={form.type}
              onChange={(e) => {
                const value = e.target.value as TCreateMenuItemType;
                setForm({
                  ...form,
                  type: value,
                  cible: form.type === value ? form.cible : '',
                });
              }}
            >
              {typeOptions.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>

          {form.type === 'agent' && (
            <div className="flex flex-col gap-1">
              <Label htmlFor="cm-agent">{localize('com_ui_create_menu_field_agent')}</Label>
              <select
                id="cm-agent"
                className={selectClassName}
                value={form.cible}
                onChange={(e) => setForm({ ...form, cible: e.target.value })}
              >
                <option value="">{localize('com_ui_create_menu_select_agent')}</option>
                {agentOptions.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </div>
          )}
          {form.type === 'prompt' && (
            <div className="flex flex-col gap-1">
              <Label htmlFor="cm-cible">{localize('com_ui_create_menu_field_prompt')}</Label>
              <textarea
                id="cm-cible"
                className={cn(selectClassName, 'min-h-20 resize-y')}
                value={form.cible}
                onChange={(e) => setForm({ ...form, cible: e.target.value })}
                rows={3}
              />
            </div>
          )}
          {form.type === 'lien' && (
            <>
              <div className="flex flex-col gap-1">
                <Label htmlFor="cm-url">{localize('com_ui_create_menu_field_url')}</Label>
                <Input
                  id="cm-url"
                  value={form.cible}
                  placeholder="https://"
                  onChange={(e) => setForm({ ...form, cible: e.target.value })}
                />
              </div>
              <label className="flex items-center gap-2 text-sm">
                <Checkbox
                  aria-label={localize('com_ui_create_menu_field_new_tab')}
                  checked={form.nouvelOnglet === true}
                  onCheckedChange={(checked) =>
                    setForm({ ...form, nouvelOnglet: checked === true })
                  }
                />
                {localize('com_ui_create_menu_field_new_tab')}
              </label>
            </>
          )}

          <label className="flex items-center gap-2 text-sm">
            <Checkbox
              aria-label={localize('com_ui_create_menu_field_active')}
              checked={form.actif === true}
              onCheckedChange={(checked) => setForm({ ...form, actif: checked === true })}
            />
            {localize('com_ui_create_menu_field_active')}
          </label>

          <label className="flex items-center gap-2 text-sm">
            <Checkbox
              aria-label={localize('com_ui_create_menu_field_for_all')}
              checked={form.pourTous === true}
              onCheckedChange={(checked) => setForm({ ...form, pourTous: checked === true })}
            />
            {localize('com_ui_create_menu_field_for_all')}
          </label>

          <div className="flex flex-col gap-2">
            <Label htmlFor="cm-group-search">{localize('com_ui_create_menu_field_groups')}</Label>
            <Input
              id="cm-group-search"
              value={groupSearch}
              placeholder={localize('com_ui_create_menu_search_groups')}
              onChange={(e) => setGroupSearch(e.target.value)}
            />
            <div className="border-border-light max-h-48 overflow-y-auto rounded-lg border p-2">
              {groups.length === 0 ? (
                <p className="text-text-tertiary text-xs">
                  {localize('com_ui_create_menu_no_groups')}
                </p>
              ) : (
                groups.map((group) => {
                  const checked = (form.groupes ?? []).includes(group.id);
                  return (
                    <label
                      key={group.id}
                      className="hover:bg-surface-hover flex cursor-pointer items-center gap-2 rounded-md px-2 py-1.5 text-sm"
                    >
                      <Checkbox
                        aria-label={group.name}
                        checked={checked}
                        onCheckedChange={() => toggleGroup(group.id)}
                      />
                      <span className="min-w-0 flex-1 truncate">{group.name}</span>
                      <span
                        className={cn(
                          'text-3xs rounded-md px-1.5 py-0.5 font-medium uppercase',
                          group.source === 'entra'
                            ? 'bg-surface-submit/15 text-text-primary'
                            : 'bg-surface-tertiary text-text-secondary',
                        )}
                      >
                        {group.source === 'entra'
                          ? localize('com_ui_create_menu_badge_entra')
                          : localize('com_ui_create_menu_badge_local')}
                      </span>
                    </label>
                  );
                })
              )}
            </div>
          </div>

          <div className="flex justify-end gap-2">
            <Button type="button" variant="outline" onClick={() => setForm(null)}>
              {localize('com_ui_cancel')}
            </Button>
            <Button
              type="button"
              variant="submit"
              disabled={
                !form.label.trim() ||
                !form.cible.trim() ||
                createMutation.isLoading ||
                updateMutation.isLoading
              }
              onClick={save}
            >
              {localize('com_ui_save')}
            </Button>
          </div>
        </div>
      ) : null}

      <OGDialog open={deleteId != null} onOpenChange={(open) => !open && setDeleteId(null)}>
        <OGDialogTemplate
          title={localize('com_ui_delete')}
          className="max-w-md"
          main={
            <p className="text-text-secondary text-sm">
              {localize('com_ui_create_menu_delete_confirm')}
            </p>
          }
          selection={{
            selectHandler: confirmDelete,
            selectClasses: 'bg-surface-submit text-white',
            selectText: localize('com_ui_delete'),
          }}
        />
      </OGDialog>
    </div>
  );
}
