'use strict';

var pptx = require('ooxml-core/pptx');

// src/pptx/render/model3d-scene.ts

// src/pptx/render/model3d-scene-descriptor.ts
var EMU_PER_METER = 914400;
var DEFAULT_MODEL3D_FOV_DEG = 50;
var DEFAULT_MODEL3D_CAMERA = {
  framing: "default",
  kind: "perspective",
  fovDeg: DEFAULT_MODEL3D_FOV_DEG,
  position: [0, 0, 5],
  up: [0, 1, 0],
  target: [0, 0, 0]
};
var DEFAULT_MODEL3D_LIGHTS = [
  { kind: "ambient", color: "#ffffff", intensity: 0.5 },
  { kind: "directional", color: "#ffffff", intensity: 1, position: [5, 5, 5] },
  { kind: "directional", color: "#ffffff", intensity: 0.3, position: [-3, -3, 2] }
];
var metres = (v, fallback) => v ? [v.x / EMU_PER_METER, v.y / EMU_PER_METER, v.z / EMU_PER_METER] : fallback;
function unit(v) {
  if (!v) {
    return void 0;
  }
  const len = Math.hypot(v.x, v.y, v.z);
  return len > 0 ? [v.x / len, v.y / len, v.z / len] : void 0;
}
function resolveCamera(scene) {
  const cam = scene.camera;
  const position = cam?.position;
  if (!cam || !position) {
    return DEFAULT_MODEL3D_CAMERA;
  }
  const fov = cam.fovDeg !== void 0 && cam.fovDeg > 0 && cam.fovDeg < 180 ? cam.fovDeg : void 0;
  return {
    framing: "authored",
    kind: cam.projection,
    fovDeg: fov ?? DEFAULT_MODEL3D_FOV_DEG,
    position: metres(position, [0, 0, 5]),
    up: unit(cam.up) ?? [0, 1, 0],
    target: metres(cam.lookAt, [0, 0, 0])
  };
}
function resolveLight(light) {
  const base = {
    kind: light.kind,
    color: light.color ?? "#ffffff",
    intensity: Math.max(0, light.illuminance ?? (light.kind === "ambient" ? 0.5 : 1))
  };
  if (light.kind === "ambient") {
    return base;
  }
  return {
    ...base,
    ...light.position ? { position: metres(light.position, [0, 0, 0]) } : {},
    ...light.direction ? { direction: unit(light.direction) } : {},
    ...light.kind === "spot" && light.spotAngleDeg !== void 0 ? { spotAngleDeg: light.spotAngleDeg } : {}
  };
}
function resolveTransform(scene) {
  const t = scene.transform;
  if (!t) {
    return void 0;
  }
  const mpu = t.meterPerModelUnit !== void 0 && t.meterPerModelUnit > 0 ? t.meterPerModelUnit : void 0;
  const s = t.scale;
  const r = t.rotationDeg;
  return {
    ...mpu !== void 0 ? { meterPerModelUnit: mpu } : {},
    scale: s ? [s.x, s.y, s.z] : [1, 1, 1],
    rotationDeg: r ? [r.x, r.y, r.z] : [0, 0, 0],
    ...t.preTranslate && (t.preTranslate.x || t.preTranslate.y || t.preTranslate.z) ? { preTranslate: metres(t.preTranslate, [0, 0, 0]) } : {},
    postTranslate: metres(t.postTranslate, [0, 0, 0])
  };
}
function resolveModel3DSceneDescriptor(scene) {
  if (!scene) {
    return {
      authored: false,
      camera: DEFAULT_MODEL3D_CAMERA,
      lightsAuthored: false,
      lights: [...DEFAULT_MODEL3D_LIGHTS]
    };
  }
  const camera = resolveCamera(scene);
  const transform = resolveTransform(scene);
  const lights = scene.lights.length > 0 ? scene.lights.map(resolveLight) : [...DEFAULT_MODEL3D_LIGHTS];
  return {
    authored: camera.framing === "authored" || transform !== void 0 || scene.lights.length > 0,
    camera,
    lightsAuthored: scene.lights.length > 0,
    ...transform ? { transform } : {},
    lights
  };
}

// src/pptx/render/model3d-scene-apply.ts
var DEFAULT_DISTANCE = 5;
var DEG = Math.PI / 180;
function computeMetresToSceneScale(desc, maxModelDim) {
  const mpu = desc.transform?.meterPerModelUnit;
  if (mpu && maxModelDim > 0) {
    return 2 / (maxModelDim * mpu);
  }
  const cam = desc.camera;
  const dist = Math.hypot(
    cam.position[0] - cam.target[0],
    cam.position[1] - cam.target[1],
    cam.position[2] - cam.target[2]
  );
  return dist > 0 ? DEFAULT_DISTANCE / dist : 1;
}
var scaled = (v, k) => [v[0] * k, v[1] * k, v[2] * k];
function buildLight(three, light, k, authored) {
  const color = new three.Color(light.color);
  const pos = light.position ? authored ? scaled(light.position, k) : light.position : void 0;
  let obj;
  switch (light.kind) {
    case "ambient":
      return new three.AmbientLight(color, light.intensity);
    case "point":
      obj = new three.PointLight(color, light.intensity);
      break;
    case "spot": {
      const spot = new three.SpotLight(color, light.intensity);
      if (light.spotAngleDeg !== void 0) {
        spot.angle = Math.min(Math.PI / 2, Math.max(0.01, light.spotAngleDeg * DEG));
      }
      obj = spot;
      break;
    }
    default:
      obj = new three.DirectionalLight(color, light.intensity);
  }
  if (pos) {
    obj.position.set(pos[0], pos[1], pos[2]);
  } else if (light.direction) {
    const d = light.direction;
    obj.position.set(-d[0] * DEFAULT_DISTANCE, -d[1] * DEFAULT_DISTANCE, -d[2] * DEFAULT_DISTANCE);
  }
  return obj;
}
function buildModel3DRig(three, desc, aspect, maxModelDim) {
  const authoredCam = desc.camera.framing === "authored";
  const k = authoredCam || desc.transform ? computeMetresToSceneScale(desc, maxModelDim) : 1;
  const pos = authoredCam ? scaled(desc.camera.position, k) : desc.camera.position;
  const target = authoredCam ? scaled(desc.camera.target, k) : desc.camera.target;
  const distance = Math.hypot(pos[0] - target[0], pos[1] - target[1], pos[2] - target[2]);
  const fov = desc.camera.fovDeg || DEFAULT_MODEL3D_FOV_DEG;
  const halfHeight = distance * Math.tan(fov * DEG / 2);
  let camera;
  if (desc.camera.kind === "orthographic") {
    camera = new three.OrthographicCamera(
      -halfHeight * aspect,
      halfHeight * aspect,
      halfHeight,
      -halfHeight,
      0.1,
      1e3
    );
  } else {
    camera = new three.PerspectiveCamera(fov, aspect, 0.1, 1e3);
  }
  camera.position.set(pos[0], pos[1], pos[2]);
  if (authoredCam) {
    camera.up.set(desc.camera.up[0], desc.camera.up[1], desc.camera.up[2]);
  }
  camera.lookAt(target[0], target[1], target[2]);
  const lights = desc.lights.map((l) => buildLight(three, l, k, desc.lightsAuthored));
  const t = desc.transform;
  return {
    camera,
    lights,
    distance,
    placeModel(model) {
      if (!t) {
        return model;
      }
      const group = new three.Group();
      group.add(model);
      group.scale.set(t.scale[0], t.scale[1], t.scale[2]);
      group.rotation.set(t.rotationDeg[0] * DEG, t.rotationDeg[1] * DEG, t.rotationDeg[2] * DEG);
      const post = scaled(t.postTranslate, k);
      group.position.set(post[0], post[1], post[2]);
      if (t.preTranslate) {
        const pre = new three.Vector3(...scaled(t.preTranslate, k));
        group.position.add(pre.multiply(group.scale).applyEuler(group.rotation));
      }
      return group;
    },
    setAspect(next) {
      if (camera instanceof three.PerspectiveCamera) {
        camera.aspect = next;
      } else {
        camera.left = -halfHeight * next;
        camera.right = halfHeight * next;
      }
      camera.updateProjectionMatrix();
    }
  };
}

// src/pptx/render/model3d-scene.ts
var DEFAULT_MODEL_MIME = "model/gltf-binary";
function modelDataToBlobUrl(dataUrl, mimeType) {
  if (!dataUrl) {
    return void 0;
  }
  const parsed = pptx.parseDataUrlToBytes(dataUrl);
  if (!parsed) {
    return void 0;
  }
  const bytes = new Uint8Array(parsed.bytes);
  const blob = new Blob([bytes], { type: mimeType ?? DEFAULT_MODEL_MIME });
  return URL.createObjectURL(blob);
}
var THREE_UNAVAILABLE = {
  ok: false,
  resize: () => {
  },
  setInteractive: () => {
  },
  dispose: () => {
  }
};
async function loadThree() {
  try {
    return await import('three');
  } catch {
    return null;
  }
}
async function loadGltfLoaderCtor() {
  try {
    const mod = await import('three/examples/jsm/loaders/GLTFLoader.js');
    return mod.GLTFLoader;
  } catch {
    return null;
  }
}
async function loadOrbitControlsCtor() {
  try {
    const mod = await import('three/examples/jsm/controls/OrbitControls.js');
    return mod.OrbitControls;
  } catch {
    return null;
  }
}
function loadGltf(loader, url) {
  return new Promise((resolve, reject) => {
    loader.load(url, resolve, void 0, reject);
  });
}
function centerAndFit(three, root) {
  const box = new three.Box3().setFromObject(root);
  const size = new three.Vector3();
  box.getSize(size);
  const maxDim = Math.max(size.x, size.y, size.z);
  if (maxDim > 0) {
    root.scale.setScalar(2 / maxDim);
  }
  const center = new three.Vector3();
  box.getCenter(center);
  root.position.sub(center.multiplyScalar(root.scale.x));
  return maxDim;
}
async function mountModel3D(container, modelUrl, options) {
  const three = await loadThree();
  const GltfLoaderCtor = three ? await loadGltfLoaderCtor() : null;
  if (!three || !GltfLoaderCtor) {
    return THREE_UNAVAILABLE;
  }
  const width = Math.max(1, options.width);
  const height = Math.max(1, options.height);
  const renderer = new three.WebGLRenderer({ antialias: true, alpha: !options.background });
  renderer.setPixelRatio(
    Math.min(
      typeof window === "undefined" ? 1 : window.devicePixelRatio || 1,
      options.maxPixelRatio ?? 2
    )
  );
  renderer.setSize(width, height, false);
  const canvas = renderer.domElement;
  canvas.style.width = `${width}px`;
  canvas.style.height = `${height}px`;
  canvas.style.display = "block";
  canvas.style.willChange = "transform";
  container.appendChild(canvas);
  const scene = new three.Scene();
  if (options.background) {
    scene.background = new three.Color(options.background);
  }
  let gltf;
  try {
    gltf = await loadGltf(new GltfLoaderCtor(), modelUrl);
  } catch {
    renderer.dispose();
    canvas.remove();
    return THREE_UNAVAILABLE;
  }
  const model = gltf.scene;
  const maxDim = centerAndFit(three, model);
  const descriptor = resolveModel3DSceneDescriptor(options.scene);
  const rig = buildModel3DRig(three, descriptor, width / height, maxDim);
  const camera = rig.camera;
  for (const light of rig.lights) {
    scene.add(light);
  }
  scene.add(rig.placeModel(model));
  let controls = null;
  const OrbitCtrlCtor = await loadOrbitControlsCtor();
  const enableControls = (on) => {
    if (on && !controls && OrbitCtrlCtor) {
      controls = new OrbitCtrlCtor(camera, canvas);
      controls.enablePan = false;
      controls.enableZoom = true;
      controls.enableRotate = true;
      controls.minDistance = descriptor.authored ? rig.distance * 0.2 : 2;
      controls.maxDistance = descriptor.authored ? rig.distance * 4 : 20;
      controls.update();
    } else if (!on && controls) {
      controls.dispose();
      controls = null;
    }
  };
  enableControls(options.interactive ?? true);
  let frame = 0;
  let disposed = false;
  const renderLoop = () => {
    if (disposed) {
      return;
    }
    frame = requestAnimationFrame(renderLoop);
    controls?.update();
    renderer.render(scene, camera);
  };
  frame = requestAnimationFrame(renderLoop);
  const disposeModel = () => {
    model.traverse((obj) => {
      const mesh = obj;
      mesh.geometry?.dispose();
      const material = mesh.material;
      if (Array.isArray(material)) {
        for (const m of material) {
          m.dispose();
        }
      } else {
        material?.dispose();
      }
    });
  };
  return {
    ok: true,
    resize(w, h) {
      const nextW = Math.max(1, w);
      const nextH = Math.max(1, h);
      rig.setAspect(nextW / nextH);
      renderer.setSize(nextW, nextH, false);
      canvas.style.width = `${nextW}px`;
      canvas.style.height = `${nextH}px`;
    },
    setInteractive(on) {
      enableControls(on);
    },
    dispose() {
      if (disposed) {
        return;
      }
      disposed = true;
      cancelAnimationFrame(frame);
      controls?.dispose();
      disposeModel();
      scene.clear();
      renderer.dispose();
      canvas.remove();
    }
  };
}

exports.DEFAULT_MODEL3D_CAMERA = DEFAULT_MODEL3D_CAMERA;
exports.DEFAULT_MODEL3D_FOV_DEG = DEFAULT_MODEL3D_FOV_DEG;
exports.DEFAULT_MODEL3D_LIGHTS = DEFAULT_MODEL3D_LIGHTS;
exports.DEFAULT_MODEL_MIME = DEFAULT_MODEL_MIME;
exports.THREE_UNAVAILABLE = THREE_UNAVAILABLE;
exports.buildModel3DRig = buildModel3DRig;
exports.computeMetresToSceneScale = computeMetresToSceneScale;
exports.modelDataToBlobUrl = modelDataToBlobUrl;
exports.mountModel3D = mountModel3D;
exports.resolveModel3DSceneDescriptor = resolveModel3DSceneDescriptor;
