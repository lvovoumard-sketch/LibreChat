import { Types, type Model, type ClientSession } from 'mongoose';
import type { ICreateMenuItem, CreateMenuItemInput } from '~/types';
import { isCreateMenuItemVisible } from '~/utils/createMenuVisibility';
import { tenantSafeBulkWrite } from '~/utils/tenantBulkWrite';

function toObjectId(id: string | Types.ObjectId): Types.ObjectId {
  return typeof id === 'string' ? new Types.ObjectId(id) : id;
}

export type CreateMenuItemMethods = {
  listAllCreateMenuItems: (session?: ClientSession) => Promise<ICreateMenuItem[]>;
  listVisibleCreateMenuItems: (
    userGroupIds: ReadonlySet<string> | readonly string[],
    session?: ClientSession,
  ) => Promise<ICreateMenuItem[]>;
  findCreateMenuItemById: (
    id: string | Types.ObjectId,
    session?: ClientSession,
  ) => Promise<ICreateMenuItem | null>;
  createCreateMenuItem: (
    data: CreateMenuItemInput & { createdBy?: string | Types.ObjectId },
    session?: ClientSession,
  ) => Promise<ICreateMenuItem>;
  updateCreateMenuItem: (
    id: string | Types.ObjectId,
    data: Partial<CreateMenuItemInput>,
    session?: ClientSession,
  ) => Promise<ICreateMenuItem | null>;
  deleteCreateMenuItem: (
    id: string | Types.ObjectId,
    session?: ClientSession,
  ) => Promise<ICreateMenuItem | null>;
  reorderCreateMenuItems: (
    orderedIds: string[],
    session?: ClientSession,
  ) => Promise<ICreateMenuItem[]>;
};

export function createCreateMenuItemMethods(
  mongoose: typeof import('mongoose'),
): CreateMenuItemMethods {
  async function listAllCreateMenuItems(session?: ClientSession): Promise<ICreateMenuItem[]> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const query = CreateMenuItem.find({}).sort({ ordre: 1, createdAt: 1 });
    if (session) {
      query.session(session);
    }
    return (await query.lean()) as unknown as ICreateMenuItem[];
  }

  async function listVisibleCreateMenuItems(
    userGroupIds: ReadonlySet<string> | readonly string[],
    session?: ClientSession,
  ): Promise<ICreateMenuItem[]> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const query = CreateMenuItem.find({ actif: true }).sort({ ordre: 1, createdAt: 1 });
    if (session) {
      query.session(session);
    }
    const items = (await query.lean()) as unknown as ICreateMenuItem[];
    return items.filter((item) => isCreateMenuItemVisible(item, userGroupIds));
  }

  async function findCreateMenuItemById(
    id: string | Types.ObjectId,
    session?: ClientSession,
  ): Promise<ICreateMenuItem | null> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const query = CreateMenuItem.findById(id);
    if (session) {
      query.session(session);
    }
    return (await query.lean()) as unknown as ICreateMenuItem | null;
  }

  async function createCreateMenuItem(
    data: CreateMenuItemInput & { createdBy?: string | Types.ObjectId },
    session?: ClientSession,
  ): Promise<ICreateMenuItem> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const doc = new CreateMenuItem({
      label: data.label.trim(),
      description: data.description?.trim() || undefined,
      icon: data.icon?.trim() || undefined,
      type: data.type,
      cible: data.cible.trim(),
      nouvelOnglet: data.type === 'lien' ? Boolean(data.nouvelOnglet) : false,
      ordre: typeof data.ordre === 'number' ? data.ordre : 0,
      actif: data.actif === true,
      pourTous: data.pourTous === true,
      groupes: (data.groupes ?? []).map((id) => toObjectId(id)),
      createdBy: data.createdBy ? toObjectId(data.createdBy) : undefined,
    });
    if (session) {
      await doc.save({ session });
    } else {
      await doc.save();
    }
    return doc.toObject() as ICreateMenuItem;
  }

  async function updateCreateMenuItem(
    id: string | Types.ObjectId,
    data: Partial<CreateMenuItemInput>,
    session?: ClientSession,
  ): Promise<ICreateMenuItem | null> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const update: Record<string, unknown> = {};
    if (data.label !== undefined) {
      update.label = data.label.trim();
    }
    if (data.description !== undefined) {
      update.description = data.description.trim() || undefined;
    }
    if (data.icon !== undefined) {
      update.icon = data.icon.trim() || undefined;
    }
    if (data.type !== undefined) {
      update.type = data.type;
    }
    if (data.cible !== undefined) {
      update.cible = data.cible.trim();
    }
    if (data.nouvelOnglet !== undefined || data.type === 'lien') {
      const type = data.type;
      if (type === 'lien' || data.nouvelOnglet !== undefined) {
        update.nouvelOnglet = Boolean(data.nouvelOnglet);
      }
    }
    if (data.type && data.type !== 'lien') {
      update.nouvelOnglet = false;
    }
    if (data.ordre !== undefined) {
      update.ordre = data.ordre;
    }
    if (data.actif !== undefined) {
      update.actif = data.actif === true;
    }
    if (data.pourTous !== undefined) {
      update.pourTous = data.pourTous === true;
    }
    if (data.groupes !== undefined) {
      update.groupes = data.groupes.map((gid) => toObjectId(gid));
    }

    const query = CreateMenuItem.findByIdAndUpdate(id, { $set: update }, { new: true });
    if (session) {
      query.session(session);
    }
    return (await query.lean()) as unknown as ICreateMenuItem | null;
  }

  async function deleteCreateMenuItem(
    id: string | Types.ObjectId,
    session?: ClientSession,
  ): Promise<ICreateMenuItem | null> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const query = CreateMenuItem.findByIdAndDelete(id);
    if (session) {
      query.session(session);
    }
    return (await query.lean()) as unknown as ICreateMenuItem | null;
  }

  async function reorderCreateMenuItems(
    orderedIds: string[],
    session?: ClientSession,
  ): Promise<ICreateMenuItem[]> {
    const CreateMenuItem = mongoose.models.CreateMenuItem as Model<ICreateMenuItem>;
    const ops = orderedIds.map((id, index) => ({
      updateOne: {
        filter: { _id: toObjectId(id) },
        update: { $set: { ordre: index } },
      },
    }));
    if (ops.length > 0) {
      await tenantSafeBulkWrite(CreateMenuItem, ops, session ? { session } : undefined);
    }
    return listAllCreateMenuItems(session);
  }

  return {
    listAllCreateMenuItems,
    listVisibleCreateMenuItems,
    findCreateMenuItemById,
    createCreateMenuItem,
    updateCreateMenuItem,
    deleteCreateMenuItem,
    reorderCreateMenuItems,
  };
}
