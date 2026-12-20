import { bounded } from './chunk-JRJ6UC4M.js';
import { pickImage } from './chunk-RKFWYSEW.js';
import { numberInput, field } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-WFDL47XY.js';
import './chunk-ZO4V4SWP.js';
import './chunk-4KOXU7WR.js';
import './chunk-4W2AFXBW.js';
import './chunk-5BZ4E2YZ.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-4INH5I6K.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { RASTER_IMAGE_LIMITS } from 'ooxml-core/drawingml';
import { anchorToPixelBox, createGridMetrics } from 'ooxml-core/xlsx';

var sides = [
  ["cropLeft", "Left (%)"],
  ["cropTop", "Top (%)"],
  ["cropRight", "Right (%)"],
  ["cropBottom", "Bottom (%)"]
];
async function runPictureAdjustment(ctx, selected, live, apply, id, arg) {
  let {
    current: { ws, sheet, workbook, session },
    drawing,
    index
  } = selected, editEffects = (patch) => {
    live() && session.editPictureEffects(sheet, index, patch);
  }, label = ctx.commands.get(id)?.label ?? "";
  switch (id) {
    case "picture.corrections": {
      let lum = drawing.effects?.find((effect) => effect.kind === "luminance"), brightness = numberInput(ctx, (lum?.brightness ?? 0) * 100, -100, 100, 0.01), contrast = numberInput(ctx, (lum?.contrast ?? 0) * 100, -100, 100, 0.01);
      await showDialog(ctx, {
        name: "picture-corrections",
        heading: label,
        body: [field(ctx, "Brightness (%)", brightness), field(ctx, "Contrast (%)", contrast)],
        submit: () => {
          let b = bounded(brightness), c = bounded(contrast);
          if (!(b === void 0 || c === void 0 || !live()))
            return editEffects({ brightness: b / 100, contrast: c / 100 }), true;
        }
      });
      return;
    }
    case "picture.color":
      typeof arg == "boolean" && editEffects({ grayscale: arg });
      return;
    case "picture.crop": {
      let inputs = sides.map(([key, title]) => ({
        key,
        title,
        input: numberInput(
          ctx,
          Math.round((drawing.crop?.[key] ?? 0) * 1e4) / 100,
          -100,
          99,
          0.01
        )
      }));
      await showDialog(ctx, {
        name: "picture-crop",
        heading: label,
        body: inputs.map(({ title, input }) => field(ctx, title, input)),
        submit: () => {
          let crop = { cropLeft: 0, cropTop: 0, cropRight: 0, cropBottom: 0 };
          for (let { key, input } of inputs) {
            let percent = bounded(input);
            if (percent === void 0) return;
            crop[key] = percent / 100;
          }
          if (live()) {
            if (crop.cropLeft + crop.cropRight >= 1 || crop.cropTop + crop.cropBottom >= 1) {
              ctx.toast(ctx.t("Crop must leave a positive width and height."), "warning");
              return;
            }
            return session.setPictureCrop(sheet, index, crop), true;
          }
        }
      });
      return;
    }
    case "picture.change": {
      let file = await pickImage(ctx, "image/png,image/jpeg,image/gif");
      if (!file || !live()) return;
      try {
        if (file.size > RASTER_IMAGE_LIMITS.maxImageBytes) throw new RangeError();
        let bytes = new Uint8Array(await file.arrayBuffer());
        apply({ kind: "replacePicture", bytes });
      } catch {
        ctx.toast(
          ctx.t("Choose a valid PNG, JPEG or GIF within the picture size limits."),
          "warning"
        );
      }
      return;
    }
    case "picture.compress": {
      let part = drawing.partName, bytes = workbook.source?.parts.get(part);
      if (!bytes) return;
      let resolution = numberInput(ctx, 96, 48, 300), ppi = await showDialog(ctx, {
        name: "picture-compress",
        heading: label,
        body: field(ctx, "Resolution (ppi)", resolution),
        submit: () => bounded(resolution)
      });
      if (ppi === void 0 || !live() || drawing.partName !== part) return;
      try {
        let { compressPicture } = await import('./picture-compress-WCF45DBA.js');
        if (!live()) return;
        let box = anchorToPixelBox(ws, drawing.anchor, createGridMetrics(ws, { zoom: 100 })), crop = drawing.crop, image = await compressPicture(bytes, {
          width: box.w,
          height: box.h,
          ppi,
          deleteCrop: !1,
          crop: [
            crop?.cropLeft ?? 0,
            crop?.cropTop ?? 0,
            crop?.cropRight ?? 0,
            crop?.cropBottom ?? 0
          ]
        });
        if (!live() || drawing.partName !== part) return;
        if (image) {
          let compressed = new Uint8Array(await image.arrayBuffer());
          drawing.partName === part && apply({ kind: "compressPicture", bytes: compressed });
        } else
          ctx.toast(ctx.t("The picture is already smaller than the compressed result."), "info");
      } catch {
        ctx.toast(
          ctx.t("This picture could not be compressed within the picture size limits."),
          "warning"
        );
      }
    }
  }
}

export { runPictureAdjustment };
