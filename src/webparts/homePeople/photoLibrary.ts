import { SPHttpClient } from '@microsoft/sp-http';

// Where the employee pictures live. A person with no Photo URL typed in gets
// the picture in this folder whose file name matches theirs.
// (the library has also been called Photo Gallery, so both are tried)
const PHOTO_FOLDERS = ['Intranet Photos/Employees Photos', 'Photo Gallery/Employees Photos'];

export type PhotoFinder = (name: string) => string | undefined;

interface IPhotoFile {
  Name: string;
  ServerRelativeUrl: string;
}

function words(text: string): string[] {
  return text
    .normalize('NFD')
    .replace(/[̀-ͯ]/g, '')
    .toLowerCase()
    .replace(/\.[a-z0-9]{2,4}$/, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(' ')
    .filter(w => !!w);
}

/** Loads the file list once and returns a function that finds a person's picture by name ("Eva Michaloutsou" matches "E. Michaloutsou.png"). */
export async function loadPhotoFinder(spHttpClient: SPHttpClient, siteUrl: string): Promise<PhotoFinder> {
  const webPath = siteUrl.replace(/^https?:\/\/[^/]+/i, '').replace(/\/$/, '');
  const origin = (/^https?:\/\/[^/]+/i.exec(siteUrl) || [''])[0];
  const listings = await Promise.all(PHOTO_FOLDERS.map(async (path): Promise<IPhotoFile[]> => {
    const folder = `${webPath}/${path}`.replace(/'/g, "''");
    const endpoint = `${siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl='${folder}')/Files?$select=Name,ServerRelativeUrl&$top=5000`;
    try {
      const response = await spHttpClient.get(endpoint, SPHttpClient.configurations.v1);
      if (!response.ok) {
        return [];
      }
      const data: { value?: IPhotoFile[] } = await response.json();
      return data.value || [];
    } catch {
      return [];
    }
  }));
  const files = listings
    .reduce((all, list) => all.concat(list), [] as IPhotoFile[])
    .filter(f => /\.(jpe?g|png|webp)$/i.test(f.Name))
    .map(f => ({ tokens: words(f.Name), url: origin + encodeURI(f.ServerRelativeUrl) }));

  return (name: string): string | undefined => {
    const parts = words(name);
    if (parts.length < 2) {
      return undefined;
    }
    const first = parts[0];
    const last = parts[parts.length - 1];
    // Whole name first, then "first initial + surname".
    const exact = files.filter(f => f.tokens.indexOf(first) >= 0 && f.tokens.indexOf(last) >= 0)[0];
    const initial = files.filter(f => f.tokens.indexOf(last) >= 0 && f.tokens.some(t => t !== last && t.charAt(0) === first.charAt(0) && t.length <= 2))[0];
    const found = exact || initial;
    return found ? found.url : undefined;
  };
}

/** Turns a photo address into the one to show (a smaller copy of a big picture, or the address itself). */
export type PhotoDisplay = (url: string | undefined) => string | undefined;

// A picture is only shrunk when it is clearly bigger than needed: the circles are
// 90px wide, so 300px on the short side stays sharp even on high-resolution screens.
const TARGET_SIDE = 300;
const SHRINK_ABOVE = 400;

function loadImage(url: string): Promise<HTMLImageElement | undefined> {
  return new Promise(resolve => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(undefined);
    img.src = url;
  });
}

function sameOrigin(url: string): boolean {
  try {
    return new URL(url, window.location.href).origin === window.location.origin;
  } catch {
    return false;
  }
}

// Halves step by step (a single big jump is what makes photos look jagged), keeping
// the picture's proportions. Resolves to undefined whenever anything goes wrong.
async function shrink(url: string, img: HTMLImageElement): Promise<string | undefined> {
  const short = Math.min(img.naturalWidth, img.naturalHeight);
  if (!short || short <= SHRINK_ABOVE || !sameOrigin(url)) {
    return undefined;
  }
  try {
    const scale = TARGET_SIDE / short;
    const width = Math.max(1, Math.round(img.naturalWidth * scale));
    const height = Math.max(1, Math.round(img.naturalHeight * scale));
    let source: CanvasImageSource = img;
    let w = img.naturalWidth;
    let h = img.naturalHeight;
    while (w / 2 >= width && h / 2 >= height) {
      w = Math.round(w / 2);
      h = Math.round(h / 2);
      const step = document.createElement('canvas');
      step.width = w;
      step.height = h;
      const stepContext = step.getContext('2d');
      if (!stepContext) {
        return undefined;
      }
      stepContext.imageSmoothingQuality = 'high';
      stepContext.drawImage(source, 0, 0, w, h);
      source = step;
    }
    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext('2d');
    if (!context) {
      return undefined;
    }
    context.imageSmoothingQuality = 'high';
    context.drawImage(source, 0, 0, width, height);
    // A picture with see-through parts stays PNG; a normal photo becomes high-quality JPEG.
    const pixels = context.getImageData(0, 0, width, height).data;
    let seeThrough = false;
    for (let i = 3; i < pixels.length; i += 4) {
      if (pixels[i] < 255) {
        seeThrough = true;
        break;
      }
    }
    const blob: Blob | null = await new Promise(resolve => canvas.toBlob(resolve, seeThrough ? 'image/png' : 'image/jpeg', 0.92));
    if (!blob || blob.size === 0) {
      return undefined;
    }
    const small = URL.createObjectURL(blob);
    // Only used if the page really lets it show; otherwise the original stays.
    return (await loadImage(small)) ? small : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Downloads the pictures ahead of time, so the cards draw with their photos in place,
 * and makes a smaller copy of the ones that are far bigger than the circles need
 * (the original in SharePoint is never touched). Never fails and never waits longer
 * than maxWaitMs; whatever is not ready by then simply shows as it is.
 */
export function preparePhotos(urls: (string | undefined)[], maxWaitMs: number = 4000): Promise<PhotoDisplay> {
  const smaller: { [url: string]: string } = {};
  const unique = urls.filter((u, i): u is string => !!u && urls.indexOf(u) === i);
  const work = unique.map(async url => {
    const img = await loadImage(url);
    const small = img ? await shrink(url, img) : undefined;
    if (small) {
      smaller[url] = small;
    }
  });
  const display: PhotoDisplay = url => (url && smaller[url]) || url;
  return Promise.race([
    Promise.all(work).then(() => undefined),
    new Promise<void>(resolve => window.setTimeout(resolve, maxWaitMs))
  ]).then(() => display);
}
