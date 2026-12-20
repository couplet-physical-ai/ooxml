import { getCameraTransform, getBevelLightingFilterMarkup } from './chunk-XVNMXENO.js';

// src/xlsx/grid/picture-3d.ts
var serial = 0, scaled = (value, scale) => value === void 0 ? void 0 : value * scale;
function pictureCameraCss(picture, box) {
  if (!picture.scene3d) return;
  let camera = getCameraTransform(picture.scene3d, { width: box.w, height: box.h });
  if (camera.matrix3d)
    return { transform: camera.matrix3d, origin: camera.transformOrigin ?? "0 0" };
  if (camera.cameraFlatFace) return;
  let turns = [
    camera.rotateX ? `rotateX(${camera.rotateX}deg)` : "",
    camera.rotateY ? `rotateY(${camera.rotateY}deg)` : "",
    camera.rotateZ ? `rotateZ(${camera.rotateZ}deg)` : ""
  ].filter(Boolean);
  if (turns.length)
    return {
      transform: [camera.perspective ? `perspective(${camera.perspective})` : "", ...turns].filter(Boolean).join(" ")
    };
}
function paintPicture3d(node, picture, box, scale) {
  let doc = node.ownerDocument, face = doc.createElement("div");
  face.className = "xg-pic3d", Object.assign(face.style, { position: "absolute", inset: "0" }), face.append(...node.childNodes), node.append(face);
  let shape = picture.shape3d, filter = shape && getBevelLightingFilterMarkup(
    `xlsx-picture-${++serial}`,
    {
      ...shape,
      bevelTopWidth: scaled(shape.bevelTopWidth, scale),
      bevelTopHeight: scaled(shape.bevelTopHeight, scale),
      bevelBottomWidth: scaled(shape.bevelBottomWidth, scale),
      bevelBottomHeight: scaled(shape.bevelBottomHeight, scale)
    },
    picture.scene3d
  );
  if (filter) {
    let ns = "http://www.w3.org/2000/svg", svg = doc.createElementNS(ns, "svg");
    svg.setAttribute("width", "0"), svg.setAttribute("height", "0"), svg.setAttribute("aria-hidden", "true"), Object.assign(svg.style, { position: "absolute" });
    let defs = doc.createElementNS(ns, "defs");
    defs.innerHTML = filter.filterMarkup, svg.append(defs), node.append(svg), face.style.filter = filter.cssReference;
  }
  let camera = pictureCameraCss(picture, box);
  return camera && (face.style.transform = camera.transform, camera.origin && (face.style.transformOrigin = camera.origin)), { camera: !!camera, bevel: !!filter };
}

export { paintPicture3d, pictureCameraCss };
