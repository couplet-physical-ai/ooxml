// src/visio/worker-metafile.ts
var convertVisioMetafile = async (...args) => {
  let { convertMetafileToSvgTree } = await import('emf-converter');
  return convertMetafileToSvgTree(...args);
};

export { convertVisioMetafile };
