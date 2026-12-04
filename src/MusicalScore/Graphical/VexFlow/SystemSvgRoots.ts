const pageSvgs: WeakMap<SVGSVGElement, SVGSVGElement> = new WeakMap<SVGSVGElement, SVGSVGElement>();

export function registerSystemSvg(systemSvg: SVGSVGElement, pageSvg: SVGSVGElement): void {
    pageSvgs.set(systemSvg, pageSvg);
}

export function pageSvgOf(svg: SVGSVGElement): SVGSVGElement {
    return svg ? pageSvgs.get(svg) ?? svg : svg;
}
