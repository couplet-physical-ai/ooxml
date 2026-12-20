import { defaultDrawingWrap, nextFloatHeight } from './chunk-SSC5GBMW.js';
import { schema } from './chunk-QGWYIPRI.js';
import { setDrawingWrap } from 'ooxml-core/docx';
import { Slice, Fragment } from 'prosemirror-model';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';

var PICTURE_TYPES = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
  "image/bmp": "bmp"
}, pictureSerial = 0;
function newPicturePartName(contentType) {
  let extension = PICTURE_TYPES[contentType] ?? "png";
  return pictureSerial += 1, `word/media/dve-picture-${Date.now().toString(36)}-${pictureSerial}.${extension}`;
}
function fitPicture(width, height, maxWidth) {
  if (width <= 0 || height <= 0)
    return { widthPx: Math.max(1, maxWidth / 2), heightPx: Math.max(1, maxWidth / 2) };
  let scale = Math.min(1, maxWidth / width);
  return { widthPx: Math.round(width * scale), heightPx: Math.round(height * scale) };
}
async function readBytes(file) {
  return typeof file.arrayBuffer == "function" ? new Uint8Array(await file.arrayBuffer()) : new Promise((resolve, reject) => {
    let reader = new FileReader();
    reader.onload = () => resolve(new Uint8Array(reader.result)), reader.onerror = () => reject(reader.error ?? new Error("Could not read the picture.")), reader.readAsArrayBuffer(file);
  });
}
async function pictureSize(file) {
  if (typeof createImageBitmap == "function") {
    let bitmap = await createImageBitmap(file).catch(() => {
      throw new Error("The picture could not be read; the file may be damaged.");
    }), size = { width: bitmap.width, height: bitmap.height };
    return bitmap.close(), size;
  }
  return { width: 0, height: 0 };
}
async function rasterizeSvg(svg) {
  let url = URL.createObjectURL(new Blob([svg.slice()], { type: "image/svg+xml" }));
  try {
    let image = new Image();
    image.src = url, await image.decode().catch(() => {
      throw new Error("The SVG picture could not be read; the file may be damaged.");
    });
    let width = image.naturalWidth || 300, height = image.naturalHeight || 150, canvas = document.createElement("canvas");
    canvas.width = width, canvas.height = height, canvas.getContext("2d").drawImage(image, 0, 0, width, height);
    let blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
    if (!blob) throw new Error("The SVG picture could not be converted to PNG.");
    return { png: await readBytes(blob), width, height };
  } finally {
    URL.revokeObjectURL(url);
  }
}
async function stagePicture(file, maxWidthPx, partNameFor = newPicturePartName) {
  let contentType = file.type.toLowerCase(), altText = file.name.replace(/\.[^.]+$/, "");
  if (contentType === "image/svg+xml") {
    let svg = await readBytes(file), { png, width, height } = await rasterizeSvg(svg), size2 = fitPicture(width, height, maxWidthPx), partName = partNameFor("image/png");
    return {
      image: {
        relId: "",
        partName,
        svgPartName: partName.replace(/\.png$/, ".svg"),
        contentType: "image/png",
        ...size2,
        ...altText ? { altText } : {}
      },
      media: { bytes: png, contentType: "image/png" },
      svg: { bytes: svg, contentType: "image/svg+xml" }
    };
  }
  if (!PICTURE_TYPES[contentType])
    throw new Error(
      "Insert a PNG, JPEG, GIF, BMP or SVG picture; other image formats are not supported."
    );
  let bytes = await readBytes(file), size = await pictureSize(file), { widthPx, heightPx } = fitPicture(size.width, size.height, maxWidthPx);
  return {
    image: {
      relId: "",
      partName: partNameFor(contentType),
      contentType,
      widthPx,
      heightPx,
      ...altText ? { altText } : {}
    },
    media: { bytes, contentType }
  };
}
function insertPicture(view, image) {
  return insertPictures(view, [image]);
}
function insertPictures(view, images) {
  if (!images.length) return false;
  let history = wordYjsPluginKey.getState(view.state);
  history?.stopCapturing();
  let defaultWrap = defaultDrawingWrap(view.dom.ownerDocument, "picture"), height = nextFloatHeight(view.state.doc), nodes = images.map((source) => {
    let image = defaultWrap && !source.payload ? setDrawingWrap(source, defaultWrap) : source, placement = image.anchored ? { ...image.placement ?? { wrap: "none" }, relativeHeight: height++ } : image.placement;
    return schema.nodes.image.create({
      relId: image.relId,
      partName: image.partName,
      contentType: image.contentType,
      widthPx: image.widthPx,
      heightPx: image.heightPx,
      altText: image.altText ?? null,
      title: image.title ?? null,
      anchored: !!image.anchored,
      placement: placement ? JSON.stringify(placement) : null,
      transform: image.transform ? JSON.stringify(image.transform) : null,
      unsupported: null,
      svgPartName: image.svgPartName ?? null,
      payload: image.payload ? JSON.stringify(image.payload) : null
    });
  }), slice = new Slice(Fragment.fromArray(nodes), 0, 0);
  return view.dispatch(view.state.tr.replaceSelection(slice).scrollIntoView()), history?.stopCapturing(), true;
}

export { PICTURE_TYPES, fitPicture, insertPicture, insertPictures, newPicturePartName, pictureSize, readBytes, stagePicture };
