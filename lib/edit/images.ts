'use client';

import { nanoid } from 'nanoid';
import { NusaError } from '@/lib/errors';
import { clearGround } from './ground';

/** A picture ready to be shown and to be put in a PDF, which holds only JPEG and PNG. */
export interface ImageAsset {
  id: string;
  data: Uint8Array;
  type: 'jpg' | 'png';
  width: number;
  height: number;
  url: string;
  /** The picture this one was made from by clearing its background. */
  source?: string;
}

/** Enough for a whole page in print. */
const LARGEST = 3000;

export const isImage = (file: File) => /^image\/(jpeg|png|webp|gif|bmp)$/.test(file.type);

export async function takeImage(file: Blob): Promise<ImageAsset> {
  let bitmap: ImageBitmap;
  try {
    bitmap = await createImageBitmap(file);
  } catch {
    throw new NusaError('E_CORRUPT', 'Gambar tidak dapat dibuka');
  }
  try {
    const { width, height } = bitmap;
    const data = new Uint8Array(await file.arrayBuffer());
    const jpeg = file.type === 'image/jpeg';
    // Photos say in their Exif which way is up. The browser heeds it, a PDF does not.
    if (Math.max(width, height) <= LARGEST && (file.type === 'image/png' || (jpeg && !hasExif(data)))) {
      return { id: nanoid(8), data, type: jpeg ? 'jpg' : 'png', width, height, url: URL.createObjectURL(file) };
    }
    return await redrawn(bitmap, jpeg ? 'jpg' : 'png', LARGEST);
  } finally {
    bitmap.close();
  }
}

/** The same picture with its paper made see-through: a signature without its white box. */
export async function withoutGround(asset: ImageAsset): Promise<ImageAsset> {
  const bitmap = await createImageBitmap(new Blob([asset.data as BlobPart], { type: asset.type === 'jpg' ? 'image/jpeg' : 'image/png' }));
  try {
    return { ...(await redrawn(bitmap, 'png', 1600, clearGround)), source: asset.id };
  } finally {
    bitmap.close();
  }
}

async function redrawn(bitmap: ImageBitmap, type: 'jpg' | 'png', largest: number, change?: (pixels: Uint8ClampedArray) => void): Promise<ImageAsset> {
  const scale = Math.min(1, largest / Math.max(bitmap.width, bitmap.height));
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(bitmap.width * scale));
  canvas.height = Math.max(1, Math.round(bitmap.height * scale));
  const { width, height } = canvas;
  const context = canvas.getContext('2d');
  if (!context) throw new NusaError('E_UNKNOWN', 'Canvas 2D tidak tersedia');
  context.drawImage(bitmap, 0, 0, width, height);
  if (change) {
    const image = context.getImageData(0, 0, width, height);
    change(image.data);
    context.putImageData(image, 0, 0);
  }
  const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type === 'jpg' ? 'image/jpeg' : 'image/png', 0.92));
  canvas.width = 0;
  canvas.height = 0;
  if (!blob) throw new NusaError('E_OOM', 'Gagal mengolah gambar');
  return { id: nanoid(8), data: new Uint8Array(await blob.arrayBuffer()), type, width, height, url: URL.createObjectURL(blob) };
}

/** Exif sits in the first segments of a JPEG, before the picture itself. */
function hasExif(data: Uint8Array): boolean {
  const end = Math.min(data.length - 4, 65536);
  for (let i = 2; i < end; i++) if (data[i] === 0x45 && data[i + 1] === 0x78 && data[i + 2] === 0x69 && data[i + 3] === 0x66) return true;
  return false;
}
