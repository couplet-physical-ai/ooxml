/**
 * Maps a {@link ThreeViewSpec} `kind` to its lazily-imported scene factory.
 *
 * Each scene module is a separate dynamic import, so a deck with only charts
 * never downloads the SmartArt scene code (and vice versa), and nothing here
 * pulls `three` into the main bundle: scenes receive `three` through their
 * mount context.
 *
 * @module three-view/scene-registry
 */
import type { ThreeViewSceneFactory, ThreeViewSpec } from './types.js';
type SpecOf<K extends ThreeViewSpec['kind']> = Extract<ThreeViewSpec, {
    kind: K;
}>['spec'];
/** Resolve the scene factory for a spec kind. */
export declare function loadThreeViewScene<K extends ThreeViewSpec['kind']>(kind: K): Promise<ThreeViewSceneFactory<SpecOf<K>>>;
export {};
//# sourceMappingURL=scene-registry.d.ts.map