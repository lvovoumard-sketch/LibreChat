import { Schema } from 'mongoose';
import type { ICreateMenuItem } from '~/types/createMenuItem';
import { CREATE_MENU_ITEM_TYPES } from '~/types/createMenuItem';

const createMenuItemSchema: Schema<ICreateMenuItem> = new Schema<ICreateMenuItem>(
  {
    label: {
      type: String,
      required: true,
      trim: true,
      maxlength: 200,
    },
    description: {
      type: String,
      required: false,
      trim: true,
      maxlength: 500,
    },
    icon: {
      type: String,
      required: false,
      trim: true,
      maxlength: 80,
    },
    type: {
      type: String,
      enum: CREATE_MENU_ITEM_TYPES,
      required: true,
    },
    cible: {
      type: String,
      required: true,
      maxlength: 8000,
    },
    nouvelOnglet: {
      type: Boolean,
      default: false,
    },
    ordre: {
      type: Number,
      required: true,
      default: 0,
      index: true,
    },
    actif: {
      type: Boolean,
      default: false,
      index: true,
    },
    pourTous: {
      type: Boolean,
      default: false,
    },
    groupes: {
      type: [
        {
          type: Schema.Types.ObjectId,
          ref: 'Group',
        },
      ],
      default: [],
    },
    createdBy: {
      type: Schema.Types.ObjectId,
      ref: 'User',
      required: false,
    },
    tenantId: {
      type: String,
      index: true,
    },
  },
  {
    timestamps: true,
    collection: 'createmenuitems',
  },
);

createMenuItemSchema.index({ actif: 1, ordre: 1 });

const createMenuItemSchemaExport: Schema<ICreateMenuItem> = createMenuItemSchema;
export default createMenuItemSchemaExport;
