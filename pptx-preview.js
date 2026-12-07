// Reads the ZIP directory first, then expands only the parts needed for a preview.
class PptxArchive {
    static async open(file) {
        const tail = new DataView(await file.slice(-65557).arrayBuffer());
        let end = tail.byteLength - 22;
        while (end >= 0 && (tail.getUint32(end, true) !== 0x06054b50 ||
            end + 22 + tail.getUint16(end + 20, true) !== tail.byteLength)) end--;
        if (end < 0) throw new Error('Invalid ZIP directory');

        const count = tail.getUint16(end + 10, true);
        const size = tail.getUint32(end + 12, true);
        const offset = tail.getUint32(end + 16, true);
        if (count === 65535 || size > 16 * 1024 * 1024 || offset + size > file.size) {
            throw new Error('Unsupported ZIP directory');
        }
        const directory = await file.slice(offset, offset + size).arrayBuffer();
        const view = new DataView(directory);
        const decoder = new TextDecoder();
        const entries = new Map();
        let cursor = 0;
        for (let index = 0; index < count; index++) {
            if (view.getUint32(cursor, true) !== 0x02014b50) throw new Error('Invalid ZIP entry');
            const nameLength = view.getUint16(cursor + 28, true);
            const name = decoder.decode(new Uint8Array(directory, cursor + 46, nameLength));
            entries.set(name, {
                method: view.getUint16(cursor + 10, true),
                compressed: view.getUint32(cursor + 20, true),
                size: view.getUint32(cursor + 24, true),
                offset: view.getUint32(cursor + 42, true)
            });
            cursor += 46 + nameLength + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true);
        }
        return new PptxArchive(file, entries);
    }

    constructor(file, entries) {
        this.file = file;
        this.entries = entries;
    }

    async read(path) {
        const entry = this.entries.get(path);
        if (!entry) return null;
        const limit = 32 * 1024 * 1024;
        if (entry.size > limit || entry.compressed > limit) throw new Error('ZIP entry is too large');
        const header = new DataView(await this.file.slice(entry.offset, entry.offset + 30).arrayBuffer());
        if (header.getUint32(0, true) !== 0x04034b50) throw new Error('Invalid ZIP header');
        const start = entry.offset + 30 + header.getUint16(26, true) + header.getUint16(28, true);
        const data = this.file.slice(start, start + entry.compressed);
        if (entry.method === 0 && data.size === entry.size) return data;
        if (entry.method !== 8) throw new Error('Unsupported ZIP compression');

        const reader = data.stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
        const chunks = [];
        let length = 0;
        try {
            while (true) {
                const { value, done } = await reader.read();
                if (done) break;
                length += value.byteLength;
                if (length > entry.size) throw new Error('Invalid ZIP entry size');
                chunks.push(value);
            }
        } finally {
            await reader.cancel();
        }
        if (length !== entry.size) throw new Error('Incomplete ZIP entry');
        return new Blob(chunks);
    }
}

const pptxChild = (node, name) => Array.from(node?.children ?? []).find(element => element.localName === name);
const pptxChildren = (node, name) => Array.from(node?.children ?? []).filter(element => element.localName === name);
const pptxDescendants = (node, name) => Array.from(node?.getElementsByTagNameNS('*', name) ?? []);
const pptxAttr = (node, name) => node?.getAttribute(name);
const pptxRelId = (node, name = 'id') =>
    Array.from(node?.attributes ?? []).find(attr => attr.localName === name &&
        attr.namespaceURI?.endsWith('/relationships'))?.value;
const pptxNumber = (node, name, fallback = 0) => Number(pptxAttr(node, name) ?? fallback);
const pptxPercent = (node, name, fallback) => {
    const value = pptxAttr(node, name);
    if (value == null) return fallback;
    return value.endsWith('%') ? parseFloat(value) / 100 : Number(value) / 100000;
};
const pptxPixels = value => value / 9525;
const pptxFlag = value => value === '1' || value === 'true';
const pptxColorNames = { bg1: 'lt1', bg2: 'lt2', tx1: 'dk1', tx2: 'dk2' };
const pptxImageTypes = {
    png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg',
    gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml'
};

const pptxEastAsianText = /([\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}\u3000-\u303f\uff01-\uffef]+)/u;
const pptxFontSlots = { lt: 'latin', ea: 'ea', cs: 'cs' };
const pptxFontAliases = { 'BIZ UDPゴシック': 'BIZ UDPGothic', 'BIZ UDゴシック': 'BIZ UDGothic' };

class PptxPreview {
    static async open(file) {
        const preview = new PptxPreview(await PptxArchive.open(file));
        const presentation = await preview.xml('ppt/presentation.xml');
        const size = pptxChild(presentation, 'sldSz');
        preview.width = pptxPixels(pptxNumber(size, 'cx', 12192000));
        preview.height = pptxPixels(pptxNumber(size, 'cy', 6858000));
        if (!(preview.width > 0 && preview.height > 0)) throw new Error('Invalid slide size');
        preview.defaultText = pptxChild(presentation, 'defaultTextStyle');
        const relations = await preview.relations('ppt/presentation.xml');
        const slidePaths = pptxChildren(pptxChild(presentation, 'sldIdLst'), 'sldId')
            .map(id => relations.get(pptxRelId(id))?.path).filter(Boolean);
        for (let offset = 0; offset < slidePaths.length; offset += 12) {
            const batch = await Promise.all(slidePaths.slice(offset, offset + 12).map(async path => ({
                path, xml: await preview.xml(path)
            })));
            preview.slides.push(...batch.filter(slide => slide.xml && !['0', 'false'].includes(pptxAttr(slide.xml, 'show'))));
        }
        if (!preview.slides.length) throw new Error('No visible slides');
        return preview;
    }

    constructor(archive) {
        this.archive = archive;
        this.slides = [];
        this.xmlCache = new Map();
    }

    xml(path) {
        if (!path) return Promise.resolve(null);
        if (!this.xmlCache.has(path)) {
            this.xmlCache.set(path, this.archive.read(path).then(async data => {
                if (!data) return null;
                const root = new DOMParser().parseFromString(await data.text(), 'application/xml').documentElement;
                if (root.localName === 'parsererror') throw new Error('Invalid PPTX XML');
                return root;
            }));
        }
        return this.xmlCache.get(path);
    }

    async relations(path) {
        if (!path) return new Map();
        const slash = path.lastIndexOf('/');
        const directory = path.slice(0, slash + 1);
        const xml = await this.xml(directory + '_rels/' + path.slice(slash + 1) + '.rels');
        const relations = new Map();
        for (const rel of pptxChildren(xml, 'Relationship')) {
            const target = pptxAttr(rel, 'Target');
            if (!target || pptxAttr(rel, 'TargetMode') === 'External') continue;
            const url = new URL(target, 'https://pptx.invalid/' + directory);
            if (url.origin !== 'https://pptx.invalid') continue;
            relations.set(pptxAttr(rel, 'Id'), {
                path: decodeURIComponent(url.pathname.slice(1)),
                type: pptxAttr(rel, 'Type')?.split('/').pop()
            });
        }
        return relations;
    }

    async render(index) {
        const slide = this.slides[index];
        const urls = [];
        try {
            const slideRels = await this.relations(slide.path);
            const layoutPath = [...slideRels.values()].find(rel => rel.type === 'slideLayout')?.path;
            const layoutRels = await this.relations(layoutPath);
            const masterPath = [...layoutRels.values()].find(rel => rel.type === 'slideMaster')?.path;
            const masterRels = await this.relations(masterPath);
            const themePath = [...masterRels.values()].find(rel => rel.type === 'theme')?.path;
            const [layout, master, theme] = await Promise.all([this.xml(layoutPath), this.xml(masterPath), this.xml(themePath)]);
            const colorScheme = pptxDescendants(theme, 'clrScheme')[0];
            const colorMap = pptxChild(pptxChild(slide.xml, 'clrMapOvr'), 'overrideClrMapping') ??
                pptxChild(pptxChild(layout, 'clrMapOvr'), 'overrideClrMapping') ?? pptxChild(master, 'clrMap');
            const fontScheme = pptxDescendants(theme, 'fontScheme')[0];
            const context = { layout, master, fontScheme, colorScheme, colorMap, urls };
            const stage = document.createElement('div');
            stage.className = 'pptx-slide';
            Object.assign(stage.style, { width: this.width + 'px', height: this.height + 'px' });
            for (const source of [slide.xml, layout, master]) {
                const bg = pptxChild(pptxChild(source, 'cSld'), 'bg');
                if (!bg) continue;
                const background = this.fill(pptxChild(bg, 'bgPr'), context) ?? this.color(pptxChild(bg, 'bgRef'), context);
                if (background) stage.style.background = background;
                break;
            }
            if (!['0', 'false'].includes(pptxAttr(slide.xml, 'showMasterSp'))) {
                if (!['0', 'false'].includes(pptxAttr(layout, 'showMasterSp'))) {
                    await this.drawTree(master, stage, { ...context, relations: masterRels, decorative: true });
                }
                await this.drawTree(layout, stage, { ...context, relations: layoutRels, decorative: true });
            }
            await this.drawTree(slide.xml, stage, { ...context, relations: slideRels });
            return { stage, urls };
        } catch (error) {
            urls.forEach(url => URL.revokeObjectURL(url));
            throw error;
        }
    }

    color(container, context) {
        const element = Array.from(container?.children ?? []).find(node =>
            ['srgbClr', 'sysClr', 'schemeClr', 'prstClr'].includes(node.localName));
        if (!element) return null;
        let value = pptxAttr(element, 'val');
        if (element.localName === 'prstClr') return value;
        if (element.localName === 'schemeClr') {
            const name = pptxAttr(context.colorMap, value) ?? pptxColorNames[value] ?? value;
            const base = pptxChild(context.colorScheme, name)?.firstElementChild;
            value = pptxAttr(base, 'lastClr') ?? pptxAttr(base, 'val');
        } else if (element.localName === 'sysClr') {
            value = pptxAttr(element, 'lastClr');
        }
        if (!/^[a-f\d]{6}$/i.test(value ?? '')) return null;
        const shade = pptxNumber(pptxChild(element, 'shade'), 'val', 100000) / 100000;
        const tint = pptxNumber(pptxChild(element, 'tint'), 'val', 100000) / 100000;
        const luminance = pptxNumber(pptxChild(element, 'lumMod'), 'val', 100000) / 100000;
        const offset = pptxNumber(pptxChild(element, 'lumOff'), 'val') / 100000;
        const rgb = value.match(/../g).map(channel =>
            Math.round(Math.max(0, Math.min(255, (parseInt(channel, 16) * shade * tint + 255 * (1 - tint)) * luminance + 255 * offset))));
        return 'rgba(' + [...rgb, pptxNumber(pptxChild(element, 'alpha'), 'val', 100000) / 100000].join(',') + ')';
    }

    fill(properties, context) {
        if (pptxChild(properties, 'noFill')) return 'transparent';
        const gradient = pptxChild(properties, 'gradFill');
        if (gradient) {
            const stops = pptxChildren(pptxChild(gradient, 'gsLst'), 'gs')
                .sort((a, b) => pptxNumber(a, 'pos') - pptxNumber(b, 'pos'))
                .map(stop => (this.color(stop, context) ?? 'transparent') + ' ' + pptxNumber(stop, 'pos') / 1000 + '%');
            const angle = pptxNumber(pptxChild(gradient, 'lin'), 'ang') / 60000 + 90;
            if (stops.length > 1) return 'linear-gradient(' + angle + 'deg,' + stops.join(',') + ')';
        }
        return this.color(pptxChild(properties, 'solidFill'), context);
    }

    placeholder(shape) {
        return pptxDescendants(shape?.firstElementChild, 'ph')[0];
    }

    inheritedShape(source, placeholder) {
        const tree = pptxChild(pptxChild(source, 'cSld'), 'spTree');
        const candidates = pptxChildren(tree, 'sp').filter(shape => this.placeholder(shape));
        const index = pptxAttr(placeholder, 'idx');
        const type = pptxAttr(placeholder, 'type') ?? 'body';
        const matchingType = shape => {
            const candidate = pptxAttr(this.placeholder(shape), 'type') ?? 'body';
            return candidate === type || (type === 'ctrTitle' && candidate === 'title');
        };
        return (index === null || index === undefined ? null :
            candidates.find(shape => pptxAttr(this.placeholder(shape), 'idx') === index)) ?? candidates.find(matchingType);
    }

    async drawTree(root, parent, context) {
        await Promise.all(Array.from(pptxChild(pptxChild(root, 'cSld'), 'spTree')?.children ?? [])
            .map(shape => this.drawShape(shape, parent, context)));
    }

    async drawShape(shape, parent, context) {
        const kind = shape.localName;
        if (kind === 'AlternateContent') {
            const branch = pptxChild(shape, 'Fallback') ?? pptxChild(shape, 'Choice');
            await Promise.all(Array.from(branch?.children ?? []).map(child => this.drawShape(child, parent, context)));
            return;
        }
        if (!['sp', 'pic', 'cxnSp', 'grpSp', 'graphicFrame'].includes(kind)) return;
        const placeholder = this.placeholder(shape);
        if (context.decorative && placeholder) return;
        const layout = placeholder && this.inheritedShape(context.layout, placeholder);
        const master = placeholder && this.inheritedShape(context.master, this.placeholder(layout) ?? placeholder);
        const properties = pptxChild(shape, kind === 'grpSp' ? 'grpSpPr' : 'spPr');
        const xfrm = pptxChild(properties, 'xfrm') ?? pptxChild(shape, 'xfrm') ??
            pptxChild(pptxChild(layout, 'spPr'), 'xfrm') ?? pptxChild(pptxChild(master, 'spPr'), 'xfrm');
        if (!xfrm) return;

        const off = pptxChild(xfrm, 'off');
        const ext = pptxChild(xfrm, 'ext');
        const width = pptxPixels(pptxNumber(ext, 'cx'));
        const height = pptxPixels(pptxNumber(ext, 'cy'));
        const box = document.createElement('div');
        box.className = 'pptx-object';
        Object.assign(box.style, {
            left: pptxPixels(pptxNumber(off, 'x')) + 'px', top: pptxPixels(pptxNumber(off, 'y')) + 'px',
            width: width + 'px', height: height + 'px',
            transform: 'rotate(' + pptxNumber(xfrm, 'rot') / 60000 + 'deg) scale(' +
                (pptxFlag(pptxAttr(xfrm, 'flipH')) ? -1 : 1) + ',' + (pptxFlag(pptxAttr(xfrm, 'flipV')) ? -1 : 1) + ')'
        });
        parent.append(box);

        if (kind === 'grpSp') {
            const childOff = pptxChild(xfrm, 'chOff');
            const childExt = pptxChild(xfrm, 'chExt');
            const sx = width / (pptxPixels(pptxNumber(childExt, 'cx')) || width || 1);
            const sy = height / (pptxPixels(pptxNumber(childExt, 'cy')) || height || 1);
            const contents = document.createElement('div');
            contents.className = 'pptx-object';
            contents.style.transformOrigin = 'top left';
            contents.style.transform = 'scale(' + sx + ',' + sy + ') translate(' +
                -pptxPixels(pptxNumber(childOff, 'x')) + 'px,' + -pptxPixels(pptxNumber(childOff, 'y')) + 'px)';
            box.append(contents);
            await Promise.all(Array.from(shape.children).map(child => this.drawShape(child, contents, context)));
            return;
        }

        if (kind === 'pic') {
            await this.drawPicture(shape, box, context);
            return;
        }
        if (kind === 'graphicFrame') {
            this.drawTable(pptxDescendants(shape, 'tbl')[0], box, context);
            return;
        }

        const style = pptxChild(shape, 'style');
        const line = pptxChild(properties, 'ln');
        const stroke = this.fill(line, context) ?? this.color(pptxChild(style, 'lnRef'), context);
        const lineWidth = Math.max(0.5, pptxPixels(pptxNumber(line, 'w', 12700)));
        const geometry = pptxAttr(pptxChild(properties, 'prstGeom'), 'prst');
        if (kind === 'cxnSp' || geometry === 'line') {
            this.drawLine(box, width, height, line, stroke, lineWidth);
            return;
        }
        const fillRef = pptxChild(style, 'fillRef');
        box.style.background = this.fill(properties, context) ??
            (Number(pptxAttr(fillRef, 'idx')) > 0 ? this.color(fillRef, context) : null) ?? 'transparent';
        if (stroke && stroke !== 'transparent' && (line || Number(pptxAttr(pptxChild(style, 'lnRef'), 'idx')) > 0)) {
            box.style.border = lineWidth + 'px solid ' + stroke;
        }
        if (geometry === 'ellipse') box.style.borderRadius = '50%';
        if (geometry?.startsWith('round')) box.style.borderRadius = '10px';
        if (geometry === 'triangle') box.style.clipPath = 'polygon(50% 0, 100% 100%, 0 100%)';
        if (['chevron', 'homePlate'].includes(geometry)) {
            box.style.clipPath = 'polygon(0 0, 82% 0, 100% 50%, 82% 100%, 0 100%, ' +
                (geometry === 'chevron' ? '18%' : '0') + ' 50%)';
        }
        const fontRef = pptxChild(style, 'fontRef');
        this.drawText(pptxChild(shape, 'txBody'), box, context, {
            layout: pptxChild(layout, 'txBody'), master: pptxChild(master, 'txBody'),
            type: pptxAttr(placeholder, 'type'),
            color: this.color(fontRef, context), themeIndex: pptxAttr(fontRef, 'idx')
        });
    }

    drawLine(box, width, height, line, stroke, thickness) {
        if (stroke === 'transparent') return;
        const length = Math.hypot(width, height);
        const bar = document.createElement('div');
        const color = stroke ?? '#334155';
        Object.assign(bar.style, {
            position: 'absolute', width: length + 'px', top: -thickness / 2 + 'px', transformOrigin: 'left center',
            transform: 'rotate(' + Math.atan2(height, width) + 'rad)',
            borderTop: thickness + 'px ' + (pptxChild(line, 'prstDash') ? 'dashed ' : 'solid ') + color
        });
        for (const [end, side] of [['headEnd', 'left'], ['tailEnd', 'right']]) {
            const type = pptxAttr(pptxChild(line, end), 'type');
            if (!type || type === 'none') continue;
            const tip = document.createElement('span');
            const size = Math.max(4, thickness * 3);
            Object.assign(tip.style, {
                position: 'absolute', [side]: '0', top: -(size + thickness / 2) + 'px',
                borderTop: size + 'px solid transparent', borderBottom: size + 'px solid transparent',
                [side === 'left' ? 'borderRight' : 'borderLeft']: size * 2 + 'px solid ' + color
            });
            bar.append(tip);
        }
        box.append(bar);
    }

    async drawPicture(shape, box, context) {
        const fill = pptxChild(shape, 'blipFill');
        const id = pptxRelId(pptxChild(fill, 'blip'), 'embed');
        const path = context.relations.get(id)?.path;
        const mime = pptxImageTypes[path?.split('.').pop().toLowerCase()];
        if (!mime) return;
        const data = await this.archive.read(path).catch(() => null);
        if (!data) return;
        const url = URL.createObjectURL(new Blob([data], { type: mime }));
        context.urls.push(url);
        const image = document.createElement('img');
        image.alt = '';
        image.draggable = false;
        image.src = url;
        const crop = pptxChild(fill, 'srcRect');
        const [left, top, right, bottom] = ['l', 't', 'r', 'b'].map(edge => pptxNumber(crop, edge) / 100000);
        const visibleWidth = Math.max(0.01, 1 - left - right);
        const visibleHeight = Math.max(0.01, 1 - top - bottom);
        Object.assign(image.style, {
            position: 'absolute', left: -left / visibleWidth * 100 + '%', top: -top / visibleHeight * 100 + '%',
            width: 100 / visibleWidth + '%', height: 100 / visibleHeight + '%'
        });
        box.style.overflow = 'hidden';
        box.append(image);
    }

    themeTypeface(context, themeIndex, slot, language) {
        const fonts = pptxChild(context.fontScheme, themeIndex + 'Font');
        const typeface = pptxAttr(pptxChild(fonts, slot), 'typeface');
        if (typeface || slot !== 'ea') return typeface;

        const code = language.split('-')[0];
        const script = { ja: 'Jpan', ko: 'Hang', zh: /hant|tw|hk|mo/i.test(language) ? 'Hant' : 'Hans' }[code];
        return pptxAttr(pptxChildren(fonts, 'font').find(font => pptxAttr(font, 'script') === script), 'typeface');
    }

    fontFamily(styles, context, themeIndex, language, eastAsian) {
        const typeface = slot => {
            const specified = styles.map(style => pptxAttr(pptxChild(style, slot), 'typeface')).find(Boolean);
            const reference = specified?.match(/^\+(mj|mn)-(lt|ea|cs)$/);
            if (reference) {
                return this.themeTypeface(context, reference[1] === 'mj' ? 'major' : 'minor', pptxFontSlots[reference[2]], language);
            }
            return specified || this.themeTypeface(context, themeIndex, slot, language);
        };
        const slots = eastAsian ? ['ea', 'latin'] : ['latin', 'ea'];
        const names = slots.map(typeface).filter(Boolean).flatMap(name => [name, pptxFontAliases[name]]).filter(Boolean);
        return [...new Set(names)].map(name => JSON.stringify(name)).concat("'Yu Gothic'", 'Meiryo', 'sans-serif').join(', ');
    }

    drawText(body, box, context, inherited = {}) {
        const paragraphs = pptxChildren(body, 'p');
        if (!paragraphs.length) return;
        const bodyStyles = [body, inherited.layout, inherited.master].map(source => pptxChild(source, 'bodyPr'));
        const property = (sources, key, fallback) =>
            sources.map(source => pptxAttr(source, key)).find(value => value !== null && value !== undefined) ?? fallback;
        const text = document.createElement('div');
        text.className = 'pptx-text';
        const anchor = property(bodyStyles, 'anchor', 't');
        Object.assign(text.style, {
            justifyContent: { ctr: 'center', b: 'end' }[anchor] ?? 'start',
            padding: ['tIns', 'rIns', 'bIns', 'lIns'].map((key, i) =>
                pptxPixels(Number(property(bodyStyles, key, i % 2 ? 91440 : 45720))) + 'px').join(' '),
            whiteSpace: property(bodyStyles, 'wrap') === 'none' ? 'pre' : 'pre-wrap'
        });
        box.append(text);
        const autoFit = bodyStyles.flatMap(style => Array.from(style?.children ?? []))
            .find(style => ['normAutofit', 'noAutofit', 'spAutoFit'].includes(style.localName));
        const fontScale = pptxPercent(autoFit, 'fontScale', 1);
        const lineReduction = pptxPercent(autoFit, 'lnSpcReduction', 0);
        const isTitle = ['title', 'ctrTitle'].includes(inherited.type);
        const themeIndex = ['major', 'minor'].includes(inherited.themeIndex) ? inherited.themeIndex : isTitle ? 'major' : 'minor';
        const masterStyles = pptxChild(context.master, 'txStyles');
        const masterStyle = pptxChild(masterStyles, isTitle ? 'titleStyle' :
            inherited.type === 'body' ? 'bodyStyle' : 'otherStyle');
        for (const paragraph of paragraphs) {
            const p = pptxChild(paragraph, 'pPr');
            const level = pptxNumber(p, 'lvl') + 1;
            const levelStyle = source => pptxChild(source, 'lvl' + level + 'pPr');
            const paragraphStyles = [p, ...[body, inherited.layout, inherited.master].map(source =>
                levelStyle(pptxChild(source, 'lstStyle'))),
                pptxChild(pptxChild(inherited.layout, 'p'), 'pPr'),
                pptxChild(pptxChild(inherited.master, 'p'), 'pPr'),
                levelStyle(masterStyle), levelStyle(this.defaultText)];
            const defaults = paragraphStyles.map(style => pptxChild(style, 'defRPr'));
            const row = document.createElement('div');
            row.style.textAlign = { ctr: 'center', r: 'right', just: 'justify' }[property(paragraphStyles, 'algn')] ?? 'left';
            // A paragraph-level font size would also set the minimum height of each wrapped line.
            row.style.fontSize = '0';
            row.style.lineHeight = '0';
            row.style.marginLeft = pptxPixels(Number(property(paragraphStyles, 'marL', 0))) + 'px';
            const spacing = name => paragraphStyles.map(style => pptxChild(style, name)).find(Boolean);
            const lineSpacing = spacing('lnSpc');
            const linePoints = pptxChild(lineSpacing, 'spcPts');
            const lineHeight = linePoints ? pptxNumber(linePoints, 'val') / 75 * fontScale + 'px' :
                String(Math.max(0, pptxPercent(pptxChild(lineSpacing, 'spcPct'), 'val', 1.15) - lineReduction));
            row.style.marginTop = pptxNumber(pptxChild(spacing('spcBef'), 'spcPts'), 'val') / 75 + 'px';
            row.style.marginBottom = pptxNumber(pptxChild(spacing('spcAft'), 'spcPts'), 'val') / 75 + 'px';
            const appendRun = (value, styles, bulletFont) => {
                const language = property(styles, 'lang', property(styles, 'altLang', 'ja-JP'));
                for (const [index, part] of value.split(pptxEastAsianText).entries()) {
                    if (!part) continue;
                    const span = document.createElement('span');
                    span.textContent = part;
                    span.lang = language;
                    span.style.fontSize = Number(property(styles, 'sz', inherited.type === 'subTitle' ? 2400 : 1800)) / 75 * fontScale + 'px';
                    span.style.lineHeight = lineHeight;
                    span.style.fontWeight = pptxFlag(property(styles, 'b')) ? '700' : '400';
                    span.style.fontStyle = pptxFlag(property(styles, 'i')) ? 'italic' : 'normal';
                    span.style.color = styles.map(style => this.fill(style, context)).find(Boolean) ?? inherited.color ?? '#000';
                    const family = this.fontFamily(styles, context, themeIndex, language, index % 2 === 1);
                    span.style.fontFamily = bulletFont ? JSON.stringify(bulletFont) + ', ' + family : family;
                    const baseline = Number(property(styles, 'baseline', 0));
                    if (baseline) span.style.verticalAlign = baseline > 0 ? 'super' : 'sub';
                    row.append(span);
                }
            };
            const bullet = paragraphStyles.map(style => Array.from(style?.children ?? [])
                .find(node => ['buChar', 'buNone', 'buAutoNum'].includes(node.localName))).find(Boolean);
            const bulletFont = paragraphStyles.map(style => pptxAttr(pptxChild(style, 'buFont'), 'typeface')).find(Boolean);
            let lineHasText = bullet?.localName === 'buChar';
            if (lineHasText) appendRun((pptxAttr(bullet, 'char') ?? '•') + ' ', defaults, bulletFont);
            for (const run of paragraph.children) {
                if (run.localName === 'br') {
                    if (!lineHasText) appendRun('\u200b', [pptxChild(run, 'rPr'), ...defaults]);
                    row.append(document.createElement('br'));
                    lineHasText = false;
                    continue;
                }
                if (['pPr', 'endParaRPr'].includes(run.localName)) continue;
                const value = pptxDescendants(run, 't').map(node => node.textContent).join('');
                if (!value) continue;
                appendRun(value, [pptxChild(run, 'rPr'), ...defaults]);
                lineHasText = true;
            }
            if (!lineHasText) appendRun('\u200b', [pptxChild(paragraph, 'endParaRPr'), ...defaults]);
            text.append(row);
        }
    }

    drawTable(table, box, context) {
        if (!table) return;
        const element = document.createElement('table');
        element.className = 'pptx-table';
        const columns = document.createElement('colgroup');
        for (const grid of pptxChildren(pptxChild(table, 'tblGrid'), 'gridCol')) {
            const column = document.createElement('col');
            column.style.width = pptxPixels(pptxNumber(grid, 'w')) + 'px';
            columns.append(column);
        }
        element.append(columns);
        for (const row of pptxChildren(table, 'tr')) {
            const tr = element.insertRow();
            tr.style.height = pptxPixels(pptxNumber(row, 'h')) + 'px';
            for (const cell of pptxChildren(row, 'tc')) {
                if (pptxFlag(pptxAttr(cell, 'hMerge')) || pptxFlag(pptxAttr(cell, 'vMerge'))) continue;
                const td = tr.insertCell();
                td.colSpan = pptxNumber(cell, 'gridSpan', 1);
                td.rowSpan = pptxNumber(cell, 'rowSpan', 1);
                td.style.background = this.fill(pptxChild(cell, 'tcPr'), context) ?? '#f1f5f9';
                this.drawText(pptxChild(cell, 'txBody'), td, context);
            }
        }
        box.append(element);
    }
}
