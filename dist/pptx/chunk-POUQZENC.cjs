'use strict';

var elementLocks = require('ooxml-core/pptx/editor/render/element-locks');



Object.defineProperty(exports, "canDrillDown", {
  enumerable: true,
  get: function () { return elementLocks.canDrillDown; }
});
Object.defineProperty(exports, "canInteractWithElement", {
  enumerable: true,
  get: function () { return elementLocks.canInteractWithElement; }
});
Object.defineProperty(exports, "elementLockTogglePatch", {
  enumerable: true,
  get: function () { return elementLocks.elementLockTogglePatch; }
});
Object.defineProperty(exports, "filterInteractableIds", {
  enumerable: true,
  get: function () { return elementLocks.filterInteractableIds; }
});
Object.defineProperty(exports, "getElementLocks", {
  enumerable: true,
  get: function () { return elementLocks.getElementLocks; }
});
Object.defineProperty(exports, "isElementInteractionLocked", {
  enumerable: true,
  get: function () { return elementLocks.isElementInteractionLocked; }
});
Object.defineProperty(exports, "isElementLocked", {
  enumerable: true,
  get: function () { return elementLocks.isElementLocked; }
});
Object.defineProperty(exports, "resolveElementInteractivity", {
  enumerable: true,
  get: function () { return elementLocks.resolveElementInteractivity; }
});
