import type { ImageObject } from 'ooxml-core/xlsx';
/** The CSS camera transform of `picture` at `box`, or undefined when the camera is face-on. */
export declare function pictureCameraCss(picture: Pick<ImageObject, 'scene3d'>, box: {
    w: number;
    h: number;
}): {
    transform: string;
    origin?: string;
} | undefined;
/**
 * Wraps what `node` shows of a picture in one face that carries the bevel filter and the camera
 * transform. Returns what it applied, for the tests and the unapplied-effects note.
 */
export declare function paintPicture3d(node: HTMLElement, picture: ImageObject, box: {
    w: number;
    h: number;
}, scale: number): {
    camera: boolean;
    bevel: boolean;
};
