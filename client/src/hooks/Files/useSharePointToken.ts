import { useAuthContext } from '~/hooks/AuthContext';
import { useGraphTokenQuery, useGetStartupConfig } from '~/data-provider';

interface UseSharePointTokenProps {
  enabled?: boolean;
  purpose: 'Pick' | 'Download';
}

interface UseSharePointTokenReturn {
  token: any;
  isLoading: boolean;
  error: any;
  /** Entra / API message safe to show in the SharePoint panel. */
  errorMessage: string | null;
  refetch: () => Promise<any>;
}

function graphTokenErrorMessage(error: unknown): string | null {
  if (error == null) {
    return null;
  }
  const data = (error as { response?: { data?: Record<string, unknown> } })?.response?.data;
  if (data && typeof data === 'object') {
    const description = data.error_description;
    if (typeof description === 'string' && description.trim()) {
      return description.trim();
    }
    const message = data.message;
    if (typeof message === 'string' && message.trim()) {
      return message.trim();
    }
  }
  if (error instanceof Error && error.message) {
    return error.message;
  }
  return null;
}

export default function useSharePointToken({
  enabled = true,
  purpose,
}: UseSharePointTokenProps): UseSharePointTokenReturn {
  const { user } = useAuthContext();
  const { data: startupConfig } = useGetStartupConfig();

  const sharePointBaseUrl = startupConfig?.sharePointBaseUrl;
  const sharePointPickerGraphScope = startupConfig?.sharePointPickerGraphScope;
  const sharePointPickerSharePointScope = startupConfig?.sharePointPickerSharePointScope;

  const isEntraIdUser = user?.provider === 'openid';
  const graphScopes =
    purpose === 'Pick' ? sharePointPickerSharePointScope : sharePointPickerGraphScope;
  const {
    data: token,
    isLoading,
    error,
    refetch,
  } = useGraphTokenQuery({
    scopes: graphScopes,
    enabled: enabled && isEntraIdUser && !!sharePointBaseUrl,
  });

  return {
    token,
    isLoading,
    error,
    errorMessage: graphTokenErrorMessage(error),
    refetch,
  };
}
