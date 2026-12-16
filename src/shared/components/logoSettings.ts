import { SPHttpClient } from '@microsoft/sp-http';

/**
 * The header logo an owner has chosen. It is kept, picture included, in one small
 * file in the site's Site Assets library, so every visitor reads the same one.
 */
export interface ILogoSettings {
  /** The picture, as a data: URL. */
  image: string;
  /** Whether the word "Compass" stays next to the picture. */
  showName: boolean;
}

const FILE_NAME = 'compass-logo.json';

// Big enough to stay sharp at the header's ~32px on a high-resolution screen.
const MAX_WIDTH = 600;
const MAX_HEIGHT = 120;
const MAX_SVG_BYTES = 300 * 1024;

function folderPath(siteUrl: string): string {
  const webPath = siteUrl.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
  return `${webPath}/SiteAssets`.replace(/'/g, "''");
}

function parse(value: unknown): ILogoSettings | undefined {
  const data = value as Partial<ILogoSettings> | undefined;
  return data && typeof data.image === 'string' && /^data:image\//i.test(data.image)
    ? { image: data.image, showName: data.showName === true }
    : undefined;
}

function cacheKey(siteUrl: string): string {
  return `compass.logo.v1.${siteUrl.toLowerCase()}`;
}

export function readCachedLogo(siteUrl?: string): ILogoSettings | undefined {
  if (!siteUrl) {
    return undefined;
  }
  try {
    const raw = window.localStorage.getItem(cacheKey(siteUrl));
    return raw ? parse(JSON.parse(raw)) : undefined;
  } catch {
    return undefined;
  }
}

function writeCachedLogo(siteUrl: string, logo: ILogoSettings | undefined): void {
  try {
    if (logo) {
      window.localStorage.setItem(cacheKey(siteUrl), JSON.stringify(logo));
    } else {
      window.localStorage.removeItem(cacheKey(siteUrl));
    }
  } catch {
    // Storage unavailable: the logo still loads, just without the cache.
  }
}

/** The chosen logo, or undefined for the built-in one. Throws when it can't be read right now. */
export async function loadLogo(client: SPHttpClient, siteUrl: string): Promise<ILogoSettings | undefined> {
  const url = `${siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl='${folderPath(siteUrl)}/${FILE_NAME}')/$value`;
  const response = await client.get(url, SPHttpClient.configurations.v1);
  if (response.status === 404) {
    writeCachedLogo(siteUrl, undefined);
    return undefined;
  }
  if (!response.ok) {
    throw new Error(`Reading the logo failed (${response.status})`);
  }
  const logo = parse(JSON.parse(await response.text()));
  writeCachedLogo(siteUrl, logo);
  return logo;
}

/** Saves the logo for the whole site; undefined goes back to the built-in one. */
export async function saveLogo(client: SPHttpClient, siteUrl: string, logo: ILogoSettings | undefined): Promise<void> {
  // A site that never stored a file there may not have the library yet.
  await client.post(`${siteUrl}/_api/web/lists/EnsureSiteAssetsLibrary()`, SPHttpClient.configurations.v1, {});
  const url = `${siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${folderPath(siteUrl)}')/Files/AddUsingPath(decodedurl='${FILE_NAME}',overwrite=true)`;
  const response = await client.post(url, SPHttpClient.configurations.v1, { body: JSON.stringify(logo || {}) });
  if (!response.ok) {
    throw new Error(response.status === 403 ? 'You do not have permission to change the logo.' : `The logo could not be saved (${response.status}).`);
  }
  writeCachedLogo(siteUrl, logo);
}

function readAsDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(new Error('The file could not be read.'));
    reader.readAsDataURL(file);
  });
}

function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('This file is not a picture that can be shown.'));
    img.src = src;
  });
}

/** Turns the picked file into the data: URL that is stored: SVG as it is, other pictures scaled down to header size. */
export async function fileToLogoImage(file: File): Promise<string> {
  const svg = file.type === 'image/svg+xml' || /\.svg$/i.test(file.name);
  if (!svg && !/^image\/(png|jpeg|webp)$/i.test(file.type)) {
    throw new Error('Please choose an SVG, PNG, JPG or WebP file.');
  }
  if (svg) {
    if (file.size > MAX_SVG_BYTES) {
      throw new Error('This SVG is too large (over 300 KB). Please choose a smaller one.');
    }
    const data = await readAsDataUrl(new Blob([file], { type: 'image/svg+xml' }));
    await loadImage(data);
    return data;
  }
  const img = await loadImage(await readAsDataUrl(file));
  const scale = Math.min(1, MAX_WIDTH / img.naturalWidth, MAX_HEIGHT / img.naturalHeight);
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.round(img.naturalWidth * scale));
  canvas.height = Math.max(1, Math.round(img.naturalHeight * scale));
  const context = canvas.getContext('2d');
  if (!context) {
    throw new Error('The picture could not be prepared.');
  }
  context.imageSmoothingQuality = 'high';
  context.drawImage(img, 0, 0, canvas.width, canvas.height);
  return canvas.toDataURL('image/png');
}
