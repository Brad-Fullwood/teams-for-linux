/**
 * Live captions core: turns snapshots of the Teams captions pane into caption
 * lines. No DOM or Electron access here, so unit tests can drive it.
 *
 * Markup, read from the Teams web bundle cached on 2026-12-01
 * (hashed-assets/237082-*.js, the v2 captions renderer):
 *   [data-tid="closed-caption-v2-window-wrapper"]
 *     [data-tid="closed-caption-v2-virtual-list-content"]
 *       one Fluent ChatMessage per caption, with
 *         [data-tid="author"]               speaker name, left out when the
 *                                           same speaker continues and the
 *                                           caption is final
 *         [data-tid="closed-caption-text"]  caption text, rewritten in place
 *                                           while Teams refines it
 *       [data-tid="closed-captions-v2-event-message"] rows such as
 *       "captions turned on", which carry no closed-caption-text node
 * Teams keeps isFinal in React state only, so "final" is inferred here: a
 * caption is final once its text has not changed for settleMs, or for
 * settleAfterNextMs when a later caption already exists. The list is
 * virtual, so nodes can disappear and be mounted again; a final line is
 * emitted once per speaker and text.
 */

const WRAPPER_SELECTOR = '[data-tid="closed-caption-v2-window-wrapper"]';
const TEXT_SELECTOR = '[data-tid="closed-caption-text"]';
const AUTHOR_SELECTOR = '[data-tid="author"]';

function clean(value) {
	return (value || '').replace(/\s+/g, ' ').trim();
}

// The outermost ancestor of a caption text node that holds no other caption,
// that is the caption's own message element. The author is looked up inside
// it, so the order of the author and body slots does not matter.
function captionRoot(textEl, wrapper) {
	let root = textEl;
	let parent = root.parentElement;
	while (parent && parent !== wrapper && parent.querySelectorAll(TEXT_SELECTOR).length === 1) {
		root = parent;
		parent = parent.parentElement;
	}
	return root;
}

/**
 * Reads the captions pane in document order. Returns
 * [{ node, speaker, text }] where speaker is null when Teams left the author
 * out (same speaker as the caption before).
 */
function readCaptionItems(wrapper) {
	return [...wrapper.querySelectorAll(TEXT_SELECTOR)].map((el) => {
		const author = captionRoot(el, wrapper).querySelector(AUTHOR_SELECTOR);
		return { node: el, speaker: clean(author?.textContent) || null, text: clean(el.textContent) };
	});
}

class CaptionTracker {
	#emit;
	#settleMs;
	#settleAfterNextMs;
	#partialIntervalMs;
	#entries = new Map();
	#emittedFinals = new Set();
	#finalOrder = [];
	#lastSpeaker = null;

	/**
	 * @param {object} options
	 * @param {(line: {at: string, speaker: string, text: string, final: boolean}) => void} options.emit
	 * @param {number} [options.settleMs] quiet time before the newest caption counts as final
	 * @param {number} [options.settleAfterNextMs] quiet time once a later caption exists
	 * @param {number} [options.partialIntervalMs] least time between two interim lines of one caption
	 */
	constructor({ emit, settleMs = 2500, settleAfterNextMs = 800, partialIntervalMs = 1000 }) {
		this.#emit = emit;
		this.#settleMs = settleMs;
		this.#settleAfterNextMs = settleAfterNextMs;
		this.#partialIntervalMs = partialIntervalMs;
	}

	/** Apply one snapshot of the pane (from readCaptionItems) taken at nowMs. */
	update(items, nowMs) {
		const seen = new Set();
		items.forEach((item, index) => {
			seen.add(item.node);
			this.#applyItem(item, index < items.length - 1, nowMs);
		});
		for (const [node, entry] of this.#entries) {
			if (!seen.has(node)) {
				// Unmounted (captions off, call ended, or scrolled out of the
				// virtual list): what it showed last is all there will be.
				this.#finalise(entry);
				this.#entries.delete(node);
			}
		}
	}

	/** Finalise everything still open, for example when the call ends. */
	flush() {
		this.update([], Date.now());
	}

	#applyItem(item, hasNext, nowMs) {
		let entry = this.#entries.get(item.node);
		if (!entry) {
			const speaker = item.speaker || this.#lastSpeaker || 'Unknown';
			entry = {
				at: new Date(nowMs).toISOString(),
				speaker,
				text: '',
				changedAt: nowMs,
				partialAt: -Infinity,
				final: false,
				known: false,
			};
			this.#entries.set(item.node, entry);
		} else if (item.speaker && item.speaker !== entry.speaker) {
			entry.speaker = item.speaker;
		}
		this.#lastSpeaker = entry.speaker;

		if (item.text !== entry.text) {
			entry.text = item.text;
			entry.changedAt = nowMs;
			entry.final = false;
			// A node mounted again by the virtual list shows a caption that
			// was already written out.
			entry.known = this.#emittedFinals.has(this.#finalKey(entry));
			if (entry.text && !entry.known && nowMs - entry.partialAt >= this.#partialIntervalMs) {
				entry.partialAt = nowMs;
				this.#emitLine(entry, false);
			}
		}

		const quietFor = nowMs - entry.changedAt;
		if (!entry.final && (quietFor >= this.#settleMs || (hasNext && quietFor >= this.#settleAfterNextMs))) {
			this.#finalise(entry);
		}
	}

	#finalise(entry) {
		if (entry.final) return;
		entry.final = true;
		if (!entry.text || entry.known) return;
		const key = this.#finalKey(entry);
		if (this.#emittedFinals.has(key)) return;
		this.#emittedFinals.add(key);
		this.#finalOrder.push(key);
		if (this.#finalOrder.length > 500) {
			this.#emittedFinals.delete(this.#finalOrder.shift());
		}
		this.#emitLine(entry, true);
	}

	#finalKey(entry) {
		return `${entry.speaker}\u0000${entry.text}`;
	}

	#emitLine(entry, final) {
		this.#emit({ at: entry.at, speaker: entry.speaker, text: entry.text, final });
	}
}

module.exports = { CaptionTracker, readCaptionItems, WRAPPER_SELECTOR, TEXT_SELECTOR };
