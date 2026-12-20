// Collaborators' selections in the grid: the core lays them out (`layoutRemoteSelections`), this
// places one coloured outline with a name tag per peer in every quadrant plane, after each paint.
// The tag sits over the cell above the selection, so it shows while the peer moves and fades once
// their selection has stayed put for a moment (`data-settled`); the outline stays.
import { layoutRemoteSelections, type RemoteSelectionBox } from 'ooxml-core/xlsx';
import { QUADRANTS } from 'ooxml-core/xlsx/ui';
import { h, place } from './dom';
import type { GridView } from './grid-view';

const TAG_HEIGHT = 16;
/** How long a peer's name tag stays after their selection last moved. */
export const REMOTE_TAG_MS = 2500;

class RemoteLayer {
	readonly element: HTMLDivElement;
	readonly #nodes: HTMLDivElement[] = [];
	/** Per node: where its peer's selection was last drawn, and the timer that settles its tag. */
	readonly #seen = new WeakMap<HTMLDivElement, { key: string; timer?: ReturnType<typeof setTimeout> }>();

	constructor(private readonly doc: Document) {
		this.element = h(doc, 'div', 'xg-remote-layer');
	}

	render(boxes: readonly RemoteSelectionBox[]): void {
		boxes.forEach((box, index) => {
			let node = this.#nodes[index];
			if (!node) {
				node = h(this.doc, 'div', 'xg-remote');
				node.append(h(this.doc, 'span', 'xg-remote-tag'));
				this.#nodes.push(node);
				this.element.append(node);
			}
			node.hidden = false;
			place(node, box.x - 1, box.y - 1, box.w + 1, box.h + 1);
			node.style.borderColor = box.color;
			node.dataset.clientId = String(box.clientId);
			node.dataset.tag = box.tag;
			node.title = box.name;
			const tag = node.firstElementChild as HTMLElement;
			tag.textContent = box.label;
			tag.style.backgroundColor = box.color;
			this.#settle(node, `${box.clientId}:${box.x},${box.y},${box.w},${box.h}`);
		});
		for (let i = boxes.length; i < this.#nodes.length; i++) {
			const node = this.#nodes[i];
			if (node) node.hidden = true;
		}
	}

	/** Shows the tag again whenever the outline moves (plane pixels: scrolling does not move it). */
	#settle(node: HTMLDivElement, key: string): void {
		const seen = this.#seen.get(node);
		if (seen?.key === key) return;
		if (seen?.timer) clearTimeout(seen.timer);
		delete node.dataset.settled;
		const timer = setTimeout(() => {
			node.dataset.settled = '';
		}, REMOTE_TAG_MS);
		this.#seen.set(node, { key, timer });
	}

	dispose(): void {
		for (const node of this.#nodes) clearTimeout(this.#seen.get(node)?.timer);
		this.element.remove();
	}
}

/** Adds the remote-selection layer to every quadrant; returns the remover. */
export function installRemoteSelections(view: GridView): () => void {
	const ctx = view.ctx;
	const layers = QUADRANTS.map((q) => {
		const layer = new RemoteLayer(view.doc);
		view.quads[q].plane.append(layer.element);
		return layer;
	});
	const hook = (): void => {
		const peers = ctx.remoteSelections?.() ?? [];
		const boxes = peers.length
			? layoutRemoteSelections(view.metrics, peers, {
					sheet: view.sheetIndex(),
					maxRow: view.extentRow,
					maxCol: view.extentCol,
					tagHeight: TAG_HEIGHT,
				})
			: [];
		for (const layer of layers) layer.render(boxes);
	};
	view.hooks.add(hook);
	const stop = ctx.onRemoteSelectionsChange?.(() => view.schedule());
	hook();
	return () => {
		stop?.();
		view.hooks.delete(hook);
		for (const layer of layers) layer.dispose();
	};
}
