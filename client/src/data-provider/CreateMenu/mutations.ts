import { useMutation, useQueryClient } from '@tanstack/react-query';
import { MutationKeys, QueryKeys, dataService } from 'librechat-data-provider';
import type {
  TCreateMenuItem,
  TCreateMenuItemPayload,
  TCreateMenuListResponse,
  TCreateMenuReorderPayload,
  TUpdateCreateMenuItemPayload,
} from 'librechat-data-provider';

function invalidateCreateMenuCaches(queryClient: ReturnType<typeof useQueryClient>) {
  void queryClient.invalidateQueries([QueryKeys.createMenu]);
  void queryClient.invalidateQueries([QueryKeys.adminCreateMenu]);
}

export const useCreateCreateMenuItemMutation = () => {
  const queryClient = useQueryClient();
  return useMutation(
    (payload: TCreateMenuItemPayload) => dataService.createCreateMenuItem(payload),
    {
      mutationKey: [MutationKeys.createCreateMenuItem],
      onSuccess: () => invalidateCreateMenuCaches(queryClient),
    },
  );
};

export const useUpdateCreateMenuItemMutation = () => {
  const queryClient = useQueryClient();
  return useMutation(
    ({ id, payload }: { id: string; payload: TUpdateCreateMenuItemPayload }) =>
      dataService.updateCreateMenuItem(id, payload),
    {
      mutationKey: [MutationKeys.updateCreateMenuItem],
      onSuccess: () => invalidateCreateMenuCaches(queryClient),
    },
  );
};

export const useDeleteCreateMenuItemMutation = () => {
  const queryClient = useQueryClient();
  return useMutation((id: string) => dataService.deleteCreateMenuItem(id), {
    mutationKey: [MutationKeys.deleteCreateMenuItem],
    onSuccess: () => invalidateCreateMenuCaches(queryClient),
  });
};

export const useReorderCreateMenuItemsMutation = () => {
  const queryClient = useQueryClient();
  return useMutation(
    (payload: TCreateMenuReorderPayload) => dataService.reorderCreateMenuItems(payload),
    {
      mutationKey: [MutationKeys.reorderCreateMenuItems],
      onSuccess: (data: TCreateMenuListResponse) => {
        queryClient.setQueryData<TCreateMenuListResponse>([QueryKeys.adminCreateMenu], data);
        invalidateCreateMenuCaches(queryClient);
      },
    },
  );
};

export type { TCreateMenuItem };
