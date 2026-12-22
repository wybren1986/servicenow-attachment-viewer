// The component build emits extra hashed chunks for `new URL(..., import.meta.url)` in
// @file-viewer. webpack then rewrites every main asset and `snc ui-component deploy`
// silently skips the component's own script. The viewer passes its own worker, so these
// paths are never used.
const fs = require('fs');
const path = require('path');

const walk = dir => fs.readdirSync(dir, { withFileTypes: true }).flatMap(e =>
	e.isDirectory() ? walk(path.join(dir, e.name)) : [path.join(dir, e.name)]);

let patched = 0;
for (const pkg of ['pptx', 'doc']) {
	for (const file of walk(path.join(__dirname, '..', 'node_modules/@file-viewer', pkg, 'dist'))) {
		if (!/\.m?js$/.test(file)) continue;
		const source = fs.readFileSync(file, 'utf8');
		if (!source.includes('import.meta.url')) continue;
		fs.writeFileSync(file, source.split('import.meta.url').join('self.location.href'));
		patched++;
	}
}
console.log('patched', patched, '@file-viewer files');

// Every dynamic import inside @file-viewer/pptx is deployed as its own dependency, all named
// `@file-viewer/pptx/<version>/index`, so they overwrite each other on the instance.
// Turn them into static imports so the library is deployed as one script.
let inlined = 0;
for (const file of walk(path.join(__dirname, '..', 'node_modules/@file-viewer/pptx/dist'))) {
	if (!file.endsWith('.js') || file.includes(`${path.sep}worker${path.sep}`)) continue;
	const imports = new Map();
	const source = fs.readFileSync(file, 'utf8').replace(/\bimport\(\s*(["'])(\.{1,2}\/[^"']+)\1\s*\)/g, (match, quote, target) => {
		if (!imports.has(target)) imports.set(target, `__avInline${imports.size}`);
		inlined++;
		return `Promise.resolve(${imports.get(target)})`;
	});
	if (!imports.size) continue;
	const header = [...imports].map(([target, name]) => `import * as ${name} from "${target}";\n`).join('');
	fs.writeFileSync(file, header + source);
}
console.log('inlined', inlined, 'dynamic imports');
