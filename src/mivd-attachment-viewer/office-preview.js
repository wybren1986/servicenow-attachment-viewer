// Static import on purpose: a dynamic import of a local file is deployed as a separate
// dependency under the component's own package name.
import { PPTX_WORKER_BASE64, PPTX_CSS_BASE64 } from './pptx-assets';

const fromBase64 = b64 => Uint8Array.from(atob(b64), c => c.charCodeAt(0));

// Lazy-load the legacy .doc renderer (@file-viewer/doc, MIT)
export const renderLegacyDoc = (buf, container) =>
	import('@file-viewer/doc').then(m => m.mountMsDoc(container, m.renderMsDoc(m.parseMsDoc(buf))));

// Lazy-load the pptx renderer (@file-viewer/pptx, Apache-2.0). The parsing Worker is
// embedded as a string (see scripts/embed-pptx-worker.js) and started from a Blob URL.
export const renderPptx = (buf, container) =>
	import('@file-viewer/pptx').then(pptx => {
		const root = container.getRootNode();
		const styleRoot = typeof ShadowRoot !== 'undefined' && root instanceof ShadowRoot ? root : undefined;
		if (styleRoot && !styleRoot.querySelector('style[data-av-pptx]')) {
			const st = document.createElement('style');
			st.setAttribute('data-av-pptx', '');
			st.textContent = new TextDecoder().decode(fromBase64(PPTX_CSS_BASE64));
			styleRoot.appendChild(st);
		}
		const workerUrl = URL.createObjectURL(new Blob([fromBase64(PPTX_WORKER_BASE64)], { type: 'text/javascript' }));
		return pptx.PptxViewer.open(buf, container, {
			styleRoot,
			workerFactory: () => new Worker(workerUrl),
			fitMode: 'contain',
			externalLinkPolicy: 'block'
		}).then(viewer => viewer.ready.then(() => viewer));
	});
