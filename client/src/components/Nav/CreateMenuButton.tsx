import { useMemo, useState, useCallback } from 'react';
import { Plus } from 'lucide-react';
import * as Ariakit from '@ariakit/react';
import * as LucideIcons from 'lucide-react';
import { useNavigate } from 'react-router-dom';
import { DropdownPopup, TooltipAnchor } from '@librechat/client';
import { EModelEndpoint, type TCreateMenuItem } from 'librechat-data-provider';
import type { MenuItemProps } from '@librechat/client';
import type { LucideIcon } from 'lucide-react';
import { useCreateMenuQuery, useGetEndpointsQuery } from '~/data-provider';
import { useAssistantsMapContext } from '~/Providers';
import useSelectMention from '~/hooks/Input/useSelectMention';
import useDirection, { inlineSide } from '~/hooks/Nav/useDirection';
import { useGetConversation, useLocalize, useNewConvo } from '~/hooks';
import { cn } from '~/utils';

function resolveLucideIcon(name?: string): LucideIcon {
  if (!name) {
    return Plus;
  }
  const icons = LucideIcons as unknown as Record<string, LucideIcon | undefined>;
  return icons[name] ?? icons[name.charAt(0).toUpperCase() + name.slice(1)] ?? Plus;
}

type CreateMenuButtonProps = {
  onNavigate?: () => void;
  layout?: 'icon' | 'row';
};

export default function CreateMenuButton({ onNavigate, layout = 'icon' }: CreateMenuButtonProps) {
  const localize = useLocalize();
  const navigate = useNavigate();
  const [isOpen, setIsOpen] = useState(false);
  const tooltipSide = inlineSide(useDirection(), 'end');
  const { data, isLoading } = useCreateMenuQuery();
  const createLabel = localize('com_ui_create');
  const isRow = layout === 'row';

  const getConversation = useGetConversation(0);
  const { newConversation } = useNewConvo();
  const assistantsMap = useAssistantsMapContext();
  const { data: endpointsConfig = {} } = useGetEndpointsQuery();
  const { onSelectEndpoint } = useSelectMention({
    modelSpecs: [],
    assistantsMap,
    endpointsConfig,
    getConversation,
    newConversation,
    returnHandlers: true,
  });

  const handleItem = useCallback(
    (item: TCreateMenuItem) => {
      if (item.type === 'lien') {
        if (item.nouvelOnglet) {
          window.open(item.cible, '_blank', 'noopener,noreferrer');
        } else {
          window.location.assign(item.cible);
        }
        onNavigate?.();
        return;
      }

      if (item.type === 'agent') {
        // Same path as sidebar favorites: switch conversation in-place.
        // URL-only /c/new?agent_id=… is a no-op when already on /c/new (useQueryParams
        // does not reset without a prompt).
        onSelectEndpoint?.(EModelEndpoint.agents, { agent_id: item.cible });
        onNavigate?.();
        return;
      }

      if (item.type === 'prompt') {
        const params = new URLSearchParams({ prompt: item.cible });
        navigate({ pathname: '/c/new', search: `?${params.toString()}` });
        onNavigate?.();
      }
    },
    [navigate, onNavigate, onSelectEndpoint],
  );

  const items: MenuItemProps[] = useMemo(() => {
    const list = data?.items ?? [];
    if (!isLoading && list.length === 0) {
      return [
        {
          id: 'empty',
          label: localize('com_ui_create_menu_empty'),
          disabled: true,
        },
      ];
    }
    return list.map((item) => {
      const Icon = resolveLucideIcon(item.icon);
      return {
        id: item.id,
        icon: <Icon className="icon-md" aria-hidden="true" />,
        label: item.description ? `${item.label} — ${item.description}` : item.label,
        ariaLabel: item.description ? `${item.label}. ${item.description}` : item.label,
        onClick: () => handleItem(item),
      };
    });
  }, [data?.items, handleItem, isLoading, localize]);

  const menuButton = (
    <Ariakit.MenuButton
      aria-label={createLabel}
      data-testid="nav-create-menu-button"
      className={cn(
        isRow
          ? 'hover:bg-surface-nav-hover flex h-10 w-full items-center justify-start gap-2 rounded-lg px-2 transition-colors'
          : 'hover:bg-surface-nav-hover flex h-9 w-9 items-center justify-center rounded-lg transition-colors',
      )}
    >
      <Plus className="text-text-primary h-5 w-5 shrink-0" aria-hidden="true" />
      {isRow && (
        <span className="text-text-primary min-w-0 truncate text-sm font-medium">
          {createLabel}
        </span>
      )}
    </Ariakit.MenuButton>
  );

  return (
    <DropdownPopup
      gutter={8}
      menuId="nav-create-menu"
      isOpen={isOpen}
      setIsOpen={setIsOpen}
      unmountOnHide={true}
      portal={true}
      focusLoop={true}
      className="z-[126] w-[min(18rem,90vw)]"
      trigger={
        isRow ? (
          menuButton
        ) : (
          <TooltipAnchor side={tooltipSide} description={createLabel} render={menuButton} />
        )
      }
      items={items}
    />
  );
}
