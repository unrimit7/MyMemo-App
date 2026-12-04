import { describe, it, expect } from 'vitest';
import { scopeSvgIds, getSvgViewBoxSize, rotateSvg } from '../src/utils/hwpViewer';

describe('HWP SVG 다중 렌더링 시 ID 충돌 방지 및 가로 페이지 크기 감지 테스트', () => {
  it('1. scopeSvgIds는 서로 다른 페이지 SVG의 동일 id(body-clip-52 등)를 고유 ID로 분리해야 한다', () => {
    const portraitSvg = `<svg viewBox="0 0 793.7 1122.5"><defs><clipPath id="body-clip-52"><rect x="96" y="188.96" width="652.36" height="857.97"/></clipPath></defs><g clip-path="url(#body-clip-52)"><rect x="100" y="200" width="500" height="50"/></g></svg>`;
    const landscapeSvg = `<svg viewBox="0 0 1122.5 793.7"><defs><clipPath id="body-clip-52"><rect x="96" y="170.06" width="981.16" height="548.06"/></clipPath></defs><g clip-path="url(#body-clip-52)"><rect x="100" y="200" width="900" height="50"/></g></svg>`;

    const scoped1 = scopeSvgIds(portraitSvg);
    const scoped2 = scopeSvgIds(landscapeSvg);

    expect(scoped1).not.toContain('id="body-clip-52"');
    expect(scoped2).not.toContain('id="body-clip-52"');

    const id1 = scoped1.match(/id="(rhwp_\d+_body-clip-52)"/)?.[1];
    const id2 = scoped2.match(/id="(rhwp_\d+_body-clip-52)"/)?.[1];
    expect(id1).toBeTruthy();
    expect(id2).toBeTruthy();
    expect(id1).not.toBe(id2);

    expect(scoped1).toContain(`clip-path="url(#${id1})"`);
    expect(scoped2).toContain(`clip-path="url(#${id2})"`);
  });

  it('2. scopeSvgIds는 href/xlink:href 및 인용된 url(#id) 참조도 함께 치환하고 일반 색상(#000000)은 건드리지 않아야 한다', () => {
    const svg = `<svg viewBox="0 0 100 100"><defs><linearGradient id="g1"><stop stop-color="#000000"/></linearGradient><g id="obj1"></g></defs><rect fill="url('#g1')"/><use xlink:href="#obj1"/><use href="#obj1"/></svg>`;
    const scoped = scopeSvgIds(svg);

    const g1Id = scoped.match(/id="(rhwp_\d+_g1)"/)?.[1];
    const obj1Id = scoped.match(/id="(rhwp_\d+_obj1)"/)?.[1];
    expect(g1Id).toBeTruthy();
    expect(obj1Id).toBeTruthy();

    expect(scoped).toContain(`stop-color="#000000"`);
    expect(scoped).toContain(`fill="url('#${g1Id}')"`);
    expect(scoped).toContain(`xlink:href="#${obj1Id}"`);
    expect(scoped).toContain(`href="#${obj1Id}"`);
  });

  it('3. getSvgViewBoxSize는 가로 페이지(1122.5 x 793.7)와 세로 페이지(793.7 x 1122.5)를 정확히 구분해야 한다', () => {
    const landscape = getSvgViewBoxSize('<svg viewBox="0 0 1122.506 793.706"></svg>');
    expect(landscape).toEqual({ width: 1122.506, height: 793.706 });
    expect(landscape!.width > landscape!.height).toBe(true);

    const portrait = getSvgViewBoxSize('<svg viewBox="0 0 793.706 1122.506"></svg>');
    expect(portrait).toEqual({ width: 793.706, height: 1122.506 });
    expect(portrait!.width > portrait!.height).toBe(false);
  });

  it('4. rotateSvg 회전 후에도 고유화된 clip-path 참조가 손상되지 않아야 한다', () => {
    const scoped = scopeSvgIds(`<svg viewBox="0 0 1122.5 793.7"><defs><clipPath id="body-clip-52"><rect x="0" y="0" width="100" height="100"/></clipPath></defs><g clip-path="url(#body-clip-52)"/></svg>`);
    const rotated = rotateSvg(scoped, 90);
    const id = scoped.match(/id="(rhwp_\d+_body-clip-52)"/)?.[1];

    expect(rotated).toContain('viewBox="0 0 793.7 1122.5"');
    expect(rotated).toContain(`id="${id}"`);
    expect(rotated).toContain(`url(#${id})`);
  });
});
