import { z } from 'zod';

export const createMenuItemTypes = ['lien', 'agent', 'prompt'] as const;
export type TCreateMenuItemType = (typeof createMenuItemTypes)[number];

export const createMenuItemSchema = z.object({
  id: z.string(),
  label: z.string(),
  description: z.string().optional().default(''),
  icon: z.string().optional().default(''),
  type: z.enum(createMenuItemTypes),
  cible: z.string(),
  nouvelOnglet: z.boolean().optional().default(false),
  ordre: z.number(),
  actif: z.boolean(),
  pourTous: z.boolean(),
  groupes: z.array(z.string()).default([]),
  groupDetails: z
    .array(
      z.object({
        id: z.string(),
        name: z.string(),
        source: z.enum(['local', 'entra']).optional(),
      }),
    )
    .optional(),
  createdBy: z.string().nullable().optional(),
  createdAt: z.union([z.string(), z.date()]).nullable().optional(),
  updatedAt: z.union([z.string(), z.date()]).nullable().optional(),
});
export type TCreateMenuItem = z.infer<typeof createMenuItemSchema>;

export const createMenuListResponseSchema = z.object({
  items: z.array(createMenuItemSchema),
});
export type TCreateMenuListResponse = z.infer<typeof createMenuListResponseSchema>;

export const createMenuGroupSchema = z.object({
  id: z.string(),
  name: z.string(),
  source: z.enum(['local', 'entra']),
  description: z.string().optional().default(''),
});
export type TCreateMenuGroup = z.infer<typeof createMenuGroupSchema>;

export const createMenuGroupsResponseSchema = z.object({
  groups: z.array(createMenuGroupSchema),
});
export type TCreateMenuGroupsResponse = z.infer<typeof createMenuGroupsResponseSchema>;

export const createMenuItemPayloadSchema = z.object({
  label: z.string().trim().min(1).max(200),
  description: z.string().max(500).optional(),
  icon: z.string().max(80).optional(),
  type: z.enum(createMenuItemTypes),
  cible: z.string().trim().min(1).max(8000),
  nouvelOnglet: z.boolean().optional(),
  ordre: z.number().optional(),
  actif: z.boolean().optional(),
  pourTous: z.boolean().optional(),
  groupes: z.array(z.string()).optional(),
});
export type TCreateMenuItemPayload = z.infer<typeof createMenuItemPayloadSchema>;

export type TUpdateCreateMenuItemPayload = Partial<TCreateMenuItemPayload>;

export const createMenuReorderPayloadSchema = z.object({
  orderedIds: z.array(z.string()).min(1),
});
export type TCreateMenuReorderPayload = z.infer<typeof createMenuReorderPayloadSchema>;
