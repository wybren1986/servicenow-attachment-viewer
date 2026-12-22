// Lazy-load the legacy .doc renderer (@file-viewer/doc, MIT)
export const renderLegacyDoc = (buf, container) =>
	import('@file-viewer/doc').then(m => m.mountMsDoc(container, m.renderMsDoc(m.parseMsDoc(buf))));

// Lazy-load the pptx renderer (@file-viewer/pptx, Apache-2.0). The parsing Worker is
// embedded as a string (see scripts/embed-pptx-worker.js) and started from a Blob URL.
export const renderPptx = (buf, container) =>
	Promise.all([import('@file-viewer/pptx'), import('./pptx-assets')]).then(([pptx, assets]) => {
		const root = container.getRootNode();
		const styleRoot = typeof ShadowRoot !== 'undefined' && root instanceof ShadowRoot ? root : undefined;
		if (styleRoot && !styleRoot.querySelector('style[data-av-pptx]')) {
			const st = document.createElement('style');
			st.setAttribute('data-av-pptx', '');
			st.textContent = assets.PPTX_CSS;
			styleRoot.appendChild(st);
		}
		const workerUrl = URL.createObjectURL(new Blob([assets.PPTX_WORKER_SOURCE], { type: 'text/javascript' }));
		return pptx.PptxViewer.open(buf, container, {
			styleRoot,
			workerFactory: () => new Worker(workerUrl),
			fitMode: 'contain',
			externalLinkPolicy: 'block'
		});
	});
