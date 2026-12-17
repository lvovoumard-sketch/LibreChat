import type { Document, Types } from 'mongoose';

export const CREATE_MENU_ITEM_TYPES = ['lien', 'agent', 'prompt'] as const;
export type CreateMenuItemType = (typeof CREATE_MENU_ITEM_TYPES)[number];

export interface ICreateMenuItem extends Document {
  _id: Types.ObjectId;
  label: string;
  description?: string;
  /** Lucide icon name (e.g. `Link`, `Bot`). */
  icon?: string;
  type: CreateMenuItemType;
  /**
   * Target payload:
   * - `lien`: http(s) URL
   * - `agent`: agent id
   * - `prompt`: text to prefill
   */
  cible: string;
  /** Open link in a new tab (only meaningful when `type === 'lien'`). */
  nouvelOnglet?: boolean;
  ordre: number;
  actif: boolean;
  pourTous: boolean;
  /** Mongo `_id`s of existing Group documents. */
  groupes: Types.ObjectId[];
  createdBy?: Types.ObjectId;
  tenantId?: string;
  createdAt?: Date;
  updatedAt?: Date;
}

export type CreateMenuItemInput = {
  label: string;
  description?: string;
  icon?: string;
  type: CreateMenuItemType;
  cible: string;
  nouvelOnglet?: boolean;
  ordre?: number;
  actif?: boolean;
  pourTous?: boolean;
  groupes?: string[];
};
