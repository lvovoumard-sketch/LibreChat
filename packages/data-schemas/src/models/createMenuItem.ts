import { Model } from 'mongoose';
import type { ICreateMenuItem } from '~/types';
import { applyTenantIsolation } from '~/models/plugins/tenantIsolation';
import createMenuItemSchema from '~/schema/createMenuItem';

export function createCreateMenuItemModel(
  mongoose: typeof import('mongoose'),
): Model<ICreateMenuItem> {
  applyTenantIsolation(createMenuItemSchema);
  return (
    mongoose.models.CreateMenuItem ||
    mongoose.model<ICreateMenuItem>('CreateMenuItem', createMenuItemSchema)
  );
}
