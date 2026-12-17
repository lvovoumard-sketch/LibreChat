import { useQuery } from '@tanstack/react-query';
import { QueryKeys, dataService } from 'librechat-data-provider';
import type { TCreateMenuListResponse, TCreateMenuGroupsResponse } from 'librechat-data-provider';
import type { UseQueryOptions, QueryObserverResult } from '@tanstack/react-query';

export const useCreateMenuQuery = (
  config?: UseQueryOptions<TCreateMenuListResponse>,
): QueryObserverResult<TCreateMenuListResponse> => {
  return useQuery<TCreateMenuListResponse>(
    [QueryKeys.createMenu],
    () => dataService.getCreateMenu(),
    {
      staleTime: 60_000,
      refetchOnWindowFocus: true,
      ...config,
    },
  );
};

export const useAdminCreateMenuQuery = (
  config?: UseQueryOptions<TCreateMenuListResponse>,
): QueryObserverResult<TCreateMenuListResponse> => {
  return useQuery<TCreateMenuListResponse>(
    [QueryKeys.adminCreateMenu],
    () => dataService.getAdminCreateMenu(),
    {
      staleTime: 30_000,
      ...config,
    },
  );
};

export const useAdminCreateMenuGroupsQuery = (
  search?: string,
  config?: UseQueryOptions<TCreateMenuGroupsResponse>,
): QueryObserverResult<TCreateMenuGroupsResponse> => {
  return useQuery<TCreateMenuGroupsResponse>(
    [QueryKeys.adminCreateMenuGroups, search ?? ''],
    () => dataService.getAdminCreateMenuGroups({ search }),
    {
      staleTime: 60_000,
      ...config,
    },
  );
};
