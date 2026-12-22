// Zoom for Word and PowerPoint previews. `null` means "fit": shrink to the available
// width, never enlarge above 100%. A number is a fixed scale.
export const ZOOM_MIN = 0.25;
export const ZOOM_MAX = 2;
export const ZOOM_STEP = 0.1;

// Deferred: zoom can change while the component is rendering.
const report = elm => setTimeout(() => elm._avOnScale && elm._avOnScale(elm._avScale));

export const applyZoom = elm => {
	const viewer = elm._pptxViewer;
	if (viewer) {
		// The pptx renderer scales itself; we only tell it the absolute percentage.
		const zoom = elm._avZoom == null ? viewer.fitScale : elm._avZoom;
		viewer.setZoom(zoom * 100).then(() => {
			elm._avScale = viewer.zoomPercent / 100;
			report(elm);
		});
		return;
	}
	const page = elm.querySelector('.av-docx-container-wrapper') || elm.firstElementChild;
	if (!page) return;
	page.style.zoom = '1';
	let scale = elm._avZoom;
	if (scale == null) {
		const width = page.scrollWidth;
		scale = width && elm.clientWidth ? Math.min(1, elm.clientWidth / width) : 1;
	}
	elm._avScale = scale;
	page.style.zoom = String(scale);
	report(elm);
};

export const setZoom = (elm, zoom) => {
	if (!elm._avResize || elm._avZoom === zoom) return;
	elm._avZoom = zoom;
	applyZoom(elm);
};

// Apply after rendering and again whenever the column changes width.
export const watchZoom = (elm, zoom, onScale) => {
	elm._avZoom = zoom;
	elm._avOnScale = onScale;
	applyZoom(elm);
	let width = elm.clientWidth;
	elm._avResize = new ResizeObserver(() => {
		if (elm.clientWidth === width) return;
		width = elm.clientWidth;
		setTimeout(() => applyZoom(elm), 100);
	});
	elm._avResize.observe(elm);
};

export const unwatchZoom = elm => {
	elm._avOnScale = null;
	if (elm._avResize) elm._avResize.disconnect();
};
