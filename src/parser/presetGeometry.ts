/**
 * Outlines of PowerPoint preset shapes (prstGeom) whose look depends on their
 * adjust values or on flipH / flipV: arrows, plus / minus signs, chevrons,
 * triangles, bent connectors.
 *
 * The definitions follow ECMA-376 presetShapeDefinitions.xml and run through
 * the same evaluator as <a:custGeom>, so adjust values (<a:avLst>) and flips are
 * honoured exactly. Symmetric presets (rect, roundRect, ellipse, …) keep their
 * native Figma nodes and are not listed here.
 */
import { ParsedElement, parseXML, getChildByLocalName, getChildren, getAttribute } from './xmlUtils';
import { CustomPath, parseCustomGeometry } from './customGeometry';

interface PresetDef {
  /** Default adjust values: name → value. */
  av: Record<string, number>;
  /** Guide formulas, in order: [name, formula]. */
  gd: Array<[string, string]>;
  /**
   * Paths: each a list of commands with points as "x,y" guide names or numbers.
   * `w`/`h` give a path its own coordinate space; `stroke: false` is a fill-only path.
   */
  paths: Array<{ fill?: 'none'; stroke?: false; w?: number; h?: number; cmds: string[] }>;
}

// Guides shared by the rectangular callouts: where the pointer leaves the box.
const CALLOUT_GUIDES: Array<[string, string]> = [
  ['dxPos', '*/ w adj1 100000'], ['dyPos', '*/ h adj2 100000'], ['xPos', '+- hc dxPos 0'], ['yPos', '+- vc dyPos 0'],
  ['dq', '*/ dxPos h w'], ['ady', 'abs dyPos'], ['adq', 'abs dq'], ['dz', '+- ady 0 adq'],
  ['xg1', '?: dxPos 7 2'], ['xg2', '?: dxPos 10 5'], ['x1', '*/ w xg1 12'], ['x2', '*/ w xg2 12'],
  ['yg1', '?: dyPos 7 2'], ['yg2', '?: dyPos 10 5'], ['y1', '*/ h yg1 12'], ['y2', '*/ h yg2 12'],
  ['t1', '?: dxPos l xPos'], ['xl', '?: dz l t1'], ['t2', '?: dyPos x1 xPos'], ['xt', '?: dz t2 x1'],
  ['t3', '?: dxPos xPos r'], ['xr', '?: dz r t3'], ['t4', '?: dyPos xPos x1'], ['xb', '?: dz t4 x1'],
  ['t5', '?: dxPos y1 yPos'], ['yl', '?: dz y1 t5'], ['t6', '?: dyPos t yPos'], ['yt', '?: dz t6 t'],
  ['t7', '?: dxPos yPos y1'], ['yr', '?: dz y1 t7'], ['t8', '?: dyPos yPos b'], ['yb', '?: dz t8 b'],
];

// Path command shorthand: "M x,y", "L x,y", "C x1,y1 x2,y2 x,y", "Q x1,y1 x,y",
// "A wR,hR stAng,swAng" (arcTo), "Z".
const PRESETS: Record<string, PresetDef> = {
  rightArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 100000 w ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['dx1', '*/ ss a2 100000'], ['x1', '+- r 0 dx1'], ['dy1', '*/ h a1 200000'],
      ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'],
    ],
    paths: [{ cmds: ['M l,y1', 'L x1,y1', 'L x1,t', 'L r,vc', 'L x1,b', 'L x1,y2', 'L l,y2', 'Z'] }],
  },
  leftArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 100000 w ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['dx2', '*/ ss a2 100000'], ['x2', '+- l dx2 0'], ['dy1', '*/ h a1 200000'],
      ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'],
    ],
    paths: [{ cmds: ['M l,vc', 'L x2,t', 'L x2,y1', 'L r,y1', 'L r,y2', 'L x2,y2', 'L x2,b', 'Z'] }],
  },
  upArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 100000 h ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['dy2', '*/ ss a2 100000'], ['y2', '+- t dy2 0'], ['dx1', '*/ w a1 200000'],
      ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'],
    ],
    paths: [{ cmds: ['M l,y2', 'L hc,t', 'L r,y2', 'L x2,y2', 'L x2,b', 'L x1,b', 'L x1,y2', 'Z'] }],
  },
  downArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 100000 h ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['dy1', '*/ ss a2 100000'], ['y1', '+- b 0 dy1'], ['dx1', '*/ w a1 200000'],
      ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'],
    ],
    paths: [{ cmds: ['M l,y1', 'L x1,y1', 'L x1,t', 'L x2,t', 'L x2,y1', 'L r,y1', 'L hc,b', 'Z'] }],
  },
  leftRightArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 50000 w ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['x2', '*/ ss a2 100000'], ['x3', '+- r 0 x2'], ['dy', '*/ h a1 200000'],
      ['y1', '+- vc 0 dy'], ['y2', '+- vc dy 0'],
    ],
    paths: [{ cmds: ['M l,vc', 'L x2,t', 'L x2,y1', 'L x3,y1', 'L x3,t', 'L r,vc', 'L x3,b', 'L x3,y2', 'L x2,y2', 'L x2,b', 'Z'] }],
  },
  plus: {
    av: { adj: 25000 },
    gd: [['a', 'pin 0 adj 50000'], ['x1', '*/ ss a 100000'], ['x2', '+- r 0 x1'], ['y2', '+- b 0 x1']],
    paths: [{ cmds: ['M l,x1', 'L x1,x1', 'L x1,t', 'L x2,t', 'L x2,x1', 'L r,x1', 'L r,y2', 'L x2,y2', 'L x2,b', 'L x1,b', 'L x1,y2', 'L l,y2', 'Z'] }],
  },
  mathPlus: {
    av: { adj1: 23520 },
    gd: [
      ['a1', 'pin 0 adj1 73490'], ['dx1', '*/ w 73490 200000'], ['dy1', '*/ h 73490 200000'],
      ['dx2', '*/ ss a1 200000'], ['x1', '+- hc 0 dx1'], ['x2', '+- hc 0 dx2'], ['x3', '+- hc dx2 0'],
      ['x4', '+- hc dx1 0'], ['y1', '+- vc 0 dy1'], ['y2', '+- vc 0 dx2'], ['y3', '+- vc dx2 0'], ['y4', '+- vc dy1 0'],
    ],
    paths: [{ cmds: ['M x1,y2', 'L x2,y2', 'L x2,y1', 'L x3,y1', 'L x3,y2', 'L x4,y2', 'L x4,y3', 'L x3,y3', 'L x3,y4', 'L x2,y4', 'L x2,y3', 'L x1,y3', 'Z'] }],
  },
  mathMinus: {
    av: { adj1: 23520 },
    gd: [
      ['a1', 'pin 0 adj1 100000'], ['dy1', '*/ h a1 200000'], ['dx1', '*/ w 73490 200000'],
      ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'], ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'],
    ],
    paths: [{ cmds: ['M x1,y1', 'L x2,y1', 'L x2,y2', 'L x1,y2', 'Z'] }],
  },
  chevron: {
    av: { adj: 50000 },
    gd: [['maxAdj', '*/ 100000 w ss'], ['a', 'pin 0 adj maxAdj'], ['x1', '*/ ss a 100000'], ['x2', '+- r 0 x1']],
    paths: [{ cmds: ['M l,t', 'L x2,t', 'L r,vc', 'L x2,b', 'L l,b', 'L x1,vc', 'Z'] }],
  },
  homePlate: {
    av: { adj: 50000 },
    gd: [['maxAdj', '*/ 100000 w ss'], ['a', 'pin 0 adj maxAdj'], ['dx1', '*/ ss a 100000'], ['x1', '+- r 0 dx1']],
    paths: [{ cmds: ['M l,t', 'L x1,t', 'L r,vc', 'L x1,b', 'L l,b', 'Z'] }],
  },
  triangle: {
    av: { adj: 50000 },
    gd: [['a', 'pin 0 adj 100000'], ['x2', '*/ w a 100000']],
    paths: [{ cmds: ['M l,b', 'L x2,t', 'L r,b', 'Z'] }],
  },
  rtTriangle: {
    av: {},
    gd: [],
    paths: [{ cmds: ['M l,t', 'L r,b', 'L l,b', 'Z'] }],
  },
  parallelogram: {
    av: { adj: 25000 },
    gd: [['maxAdj', '*/ 100000 w ss'], ['a', 'pin 0 adj maxAdj'], ['x2', '*/ ss a 100000'], ['x5', '+- r 0 x2']],
    paths: [{ cmds: ['M l,b', 'L x2,t', 'L r,t', 'L x5,b', 'Z'] }],
  },
  trapezoid: {
    av: { adj: 25000 },
    gd: [['maxAdj', '*/ 50000 w ss'], ['a', 'pin 0 adj maxAdj'], ['x2', '*/ ss a 100000'], ['x3', '+- r 0 x2']],
    paths: [{ cmds: ['M l,b', 'L x2,t', 'L x3,t', 'L r,b', 'Z'] }],
  },
  bentConnector2: {
    av: {},
    gd: [],
    paths: [{ fill: 'none', cmds: ['M l,t', 'L r,t', 'L r,b'] }],
  },
  bentConnector3: {
    av: { adj1: 50000 },
    gd: [['x1', '*/ w adj1 100000']],
    paths: [{ fill: 'none', cmds: ['M l,t', 'L x1,t', 'L x1,b', 'L r,b'] }],
  },
  // ---- Basic shapes ----
  diamond: { av: {}, gd: [], paths: [{ cmds: ['M l,vc', 'L hc,t', 'L r,vc', 'L hc,b', 'Z'] }] },
  pentagon: {
    av: { hf: 105146, vf: 110557 },
    gd: [
      ['swd2', '*/ wd2 hf 100000'], ['shd2', '*/ hd2 vf 100000'], ['svc', '*/ vc vf 100000'],
      ['dx1', 'cos swd2 1080000'], ['dx2', 'cos swd2 18360000'], ['dy1', 'sin shd2 1080000'], ['dy2', 'sin shd2 18360000'],
      ['x1', '+- hc 0 dx1'], ['x2', '+- hc 0 dx2'], ['x3', '+- hc dx2 0'], ['x4', '+- hc dx1 0'],
      ['y1', '+- svc 0 dy1'], ['y2', '+- svc 0 dy2'],
    ],
    paths: [{ cmds: ['M x1,y1', 'L hc,t', 'L x4,y1', 'L x3,y2', 'L x2,y2', 'Z'] }],
  },
  hexagon: {
    av: { adj: 25000, vf: 115470 },
    gd: [
      ['maxAdj', '*/ 50000 w ss'], ['a', 'pin 0 adj maxAdj'], ['shd2', '*/ hd2 vf 100000'],
      ['x1', '*/ ss a 100000'], ['x2', '+- r 0 x1'], ['dy1', 'sin shd2 3600000'], ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'],
    ],
    paths: [{ cmds: ['M l,vc', 'L x1,y1', 'L x2,y1', 'L r,vc', 'L x2,y2', 'L x1,y2', 'Z'] }],
  },
  octagon: {
    av: { adj: 29289 },
    gd: [['a', 'pin 0 adj 50000'], ['x1', '*/ ss a 100000'], ['x2', '+- r 0 x1'], ['y2', '+- b 0 x1']],
    paths: [{ cmds: ['M l,x1', 'L x1,t', 'L x2,t', 'L r,x1', 'L r,y2', 'L x2,b', 'L x1,b', 'L l,y2', 'Z'] }],
  },
  heart: {
    av: {},
    gd: [
      ['dx1', '*/ w 49 48'], ['dx2', '*/ w 10 48'], ['x1', '+- hc 0 dx1'], ['x2', '+- hc 0 dx2'],
      ['x3', '+- hc dx2 0'], ['x4', '+- hc dx1 0'], ['y1', '+- t 0 hd3'],
    ],
    paths: [{ cmds: ['M hc,hd4', 'C x3,y1 x4,hd4 hc,b', 'C x1,hd4 x2,y1 hc,hd4', 'Z'] }],
  },
  frame: {
    av: { adj1: 12500 },
    gd: [['a1', 'pin 0 adj1 50000'], ['x1', '*/ ss a1 100000'], ['x4', '+- r 0 x1'], ['y4', '+- b 0 x1']],
    paths: [{ cmds: ['M l,t', 'L r,t', 'L r,b', 'L l,b', 'Z', 'M x1,x1', 'L x1,y4', 'L x4,y4', 'L x4,x1', 'Z'] }],
  },
  donut: {
    av: { adj: 25000 },
    gd: [['a', 'pin 0 adj 50000'], ['dr', '*/ ss a 100000'], ['iwd2', '+- wd2 0 dr'], ['ihd2', '+- hd2 0 dr']],
    paths: [{ cmds: [
      'M l,vc', 'A wd2,hd2 cd2,cd4', 'A wd2,hd2 3cd4,cd4', 'A wd2,hd2 0,cd4', 'A wd2,hd2 cd4,cd4', 'Z',
      'M dr,vc', 'A iwd2,ihd2 cd2,-5400000', 'A iwd2,ihd2 cd4,-5400000', 'A iwd2,ihd2 0,-5400000', 'A iwd2,ihd2 3cd4,-5400000', 'Z',
    ] }],
  },
  pie: {
    av: { adj1: 0, adj2: 16200000 },
    gd: [
      ['stAng', 'pin 0 adj1 21599999'], ['enAng', 'pin 0 adj2 21599999'], ['sw1', '+- enAng 0 stAng'], ['sw2', '+- sw1 21600000 0'],
      ['swAng', '?: sw1 sw1 sw2'], ['wt1', 'sin wd2 stAng'], ['ht1', 'cos hd2 stAng'],
      ['dx1', 'cat2 wd2 ht1 wt1'], ['dy1', 'sat2 hd2 ht1 wt1'], ['x1', '+- hc dx1 0'], ['y1', '+- vc dy1 0'],
    ],
    paths: [{ cmds: ['M x1,y1', 'A wd2,hd2 stAng,swAng', 'L hc,vc', 'Z'] }],
  },
  arc: {
    av: { adj1: 16200000, adj2: 0 },
    gd: [
      ['stAng', 'pin 0 adj1 21599999'], ['enAng', 'pin 0 adj2 21599999'], ['sw1', '+- enAng 0 stAng'], ['sw2', '+- sw1 21600000 0'],
      ['swAng', '?: sw1 sw1 sw2'], ['wt1', 'sin wd2 stAng'], ['ht1', 'cos hd2 stAng'],
      ['dx1', 'cat2 wd2 ht1 wt1'], ['dy1', 'sat2 hd2 ht1 wt1'], ['x1', '+- hc dx1 0'], ['y1', '+- vc dy1 0'],
    ],
    paths: [
      { stroke: false, cmds: ['M x1,y1', 'A wd2,hd2 stAng,swAng', 'L hc,vc', 'Z'] },
      { fill: 'none', cmds: ['M x1,y1', 'A wd2,hd2 stAng,swAng'] },
    ],
  },
  blockArc: {
    av: { adj1: 10800000, adj2: 0, adj3: 25000 },
    gd: [
      ['stAng', 'pin 0 adj1 21599999'], ['istAng', 'pin 0 adj2 21599999'], ['a3', 'pin 0 adj3 50000'],
      ['sw11', '+- istAng 0 stAng'], ['sw12', '+- sw11 21600000 0'], ['swAng', '?: sw11 sw11 sw12'], ['iswAng', '+- 0 0 swAng'],
      ['wt1', 'sin wd2 stAng'], ['ht1', 'cos hd2 stAng'], ['dx1', 'cat2 wd2 ht1 wt1'], ['dy1', 'sat2 hd2 ht1 wt1'],
      ['x1', '+- hc dx1 0'], ['y1', '+- vc dy1 0'],
      ['dr', '*/ ss a3 100000'], ['iwd2', '+- wd2 0 dr'], ['ihd2', '+- hd2 0 dr'],
      ['wt2', 'sin iwd2 istAng'], ['ht2', 'cos ihd2 istAng'], ['dx2', 'cat2 iwd2 ht2 wt2'], ['dy2', 'sat2 ihd2 ht2 wt2'],
      ['x2', '+- hc dx2 0'], ['y2', '+- vc dy2 0'],
    ],
    paths: [{ cmds: ['M x1,y1', 'A wd2,hd2 stAng,swAng', 'L x2,y2', 'A iwd2,ihd2 istAng,iswAng', 'Z'] }],
  },
  can: {
    av: { adj: 25000 },
    gd: [['maxAdj', '*/ 50000 h ss'], ['a', 'pin 0 adj maxAdj'], ['y1', '*/ ss a 200000'], ['y3', '+- b 0 y1']],
    paths: [
      { stroke: false, cmds: ['M l,y1', 'A wd2,y1 cd2,-10800000', 'L r,y3', 'A wd2,y1 0,cd2', 'Z'] },
      { stroke: false, cmds: ['M l,y1', 'A wd2,y1 cd2,cd2', 'A wd2,y1 0,cd2', 'Z'] },
      { fill: 'none', cmds: ['M r,y1', 'A wd2,y1 0,cd2', 'A wd2,y1 cd2,cd2', 'L r,y3', 'A wd2,y1 0,cd2', 'L l,y1'] },
    ],
  },
  corner: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj1', '*/ 100000 h ss'], ['maxAdj2', '*/ 100000 w ss'], ['a1', 'pin 0 adj1 maxAdj1'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['x1', '*/ ss a2 100000'], ['dy1', '*/ ss a1 100000'], ['y1', '+- b 0 dy1'],
    ],
    paths: [{ cmds: ['M l,t', 'L x1,t', 'L x1,y1', 'L r,y1', 'L r,b', 'L l,b', 'Z'] }],
  },
  lightningBolt: {
    av: {}, gd: [],
    paths: [{ w: 21600, h: 21600, cmds: ['M 8472,0', 'L 12860,6080', 'L 11050,6797', 'L 16577,12007', 'L 14767,12877', 'L 21600,21600', 'L 10012,14915', 'L 12222,13987', 'L 5022,9705', 'L 7602,8382', 'L 0,3890', 'Z'] }],
  },

  // ---- Stars ----
  star4: {
    av: { adj: 12500 },
    gd: [
      ['a', 'pin 0 adj 50000'], ['iwd2', '*/ wd2 a 50000'], ['ihd2', '*/ hd2 a 50000'],
      ['sdx', 'cos iwd2 2700000'], ['sdy', 'sin ihd2 2700000'],
      ['sx1', '+- hc 0 sdx'], ['sx2', '+- hc sdx 0'], ['sy1', '+- vc 0 sdy'], ['sy2', '+- vc sdy 0'],
    ],
    paths: [{ cmds: ['M l,vc', 'L sx1,sy1', 'L hc,t', 'L sx2,sy1', 'L r,vc', 'L sx2,sy2', 'L hc,b', 'L sx1,sy2', 'Z'] }],
  },
  star5: {
    av: { adj: 19098, hf: 105146, vf: 110557 },
    gd: [
      ['a', 'pin 0 adj 50000'], ['swd2', '*/ wd2 hf 100000'], ['shd2', '*/ hd2 vf 100000'], ['svc', '*/ vc vf 100000'],
      ['dx1', 'cos swd2 1080000'], ['dx2', 'cos swd2 18360000'], ['dy1', 'sin shd2 1080000'], ['dy2', 'sin shd2 18360000'],
      ['x1', '+- hc 0 dx1'], ['x2', '+- hc 0 dx2'], ['x3', '+- hc dx2 0'], ['x4', '+- hc dx1 0'],
      ['y1', '+- svc 0 dy1'], ['y2', '+- svc 0 dy2'],
      ['iwd2', '*/ swd2 a 50000'], ['ihd2', '*/ shd2 a 50000'],
      ['sdx1', 'cos iwd2 20520000'], ['sdx2', 'cos iwd2 3240000'], ['sdy1', 'sin ihd2 3240000'], ['sdy2', 'sin ihd2 20520000'],
      ['sx1', '+- hc 0 sdx1'], ['sx2', '+- hc 0 sdx2'], ['sx3', '+- hc sdx2 0'], ['sx4', '+- hc sdx1 0'],
      ['sy1', '+- svc 0 sdy1'], ['sy2', '+- svc 0 sdy2'], ['sy3', '+- svc ihd2 0'],
    ],
    paths: [{ cmds: ['M x1,y1', 'L sx2,sy1', 'L hc,t', 'L sx3,sy1', 'L x4,y1', 'L sx4,sy2', 'L x3,y2', 'L hc,sy3', 'L x2,y2', 'L sx1,sy2', 'Z'] }],
  },
  star6: {
    av: { adj: 28868, hf: 115470 },
    gd: [
      ['a', 'pin 0 adj 50000'], ['swd2', '*/ wd2 hf 100000'], ['dx1', 'cos swd2 1800000'],
      ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'], ['y2', '+- vc hd4 0'],
      ['iwd2', '*/ swd2 a 50000'], ['ihd2', '*/ hd2 a 50000'], ['sdx2', '*/ iwd2 1 2'],
      ['sx1', '+- hc 0 iwd2'], ['sx2', '+- hc 0 sdx2'], ['sx3', '+- hc sdx2 0'], ['sx4', '+- hc iwd2 0'],
      ['sdy1', 'sin ihd2 3600000'], ['sy1', '+- vc 0 sdy1'], ['sy2', '+- vc sdy1 0'],
    ],
    paths: [{ cmds: ['M x1,hd4', 'L sx2,sy1', 'L hc,t', 'L sx3,sy1', 'L x2,hd4', 'L sx4,vc', 'L x2,y2', 'L sx3,sy2', 'L hc,b', 'L sx2,sy2', 'L x1,y2', 'L sx1,vc', 'Z'] }],
  },
  star8: {
    av: { adj: 37500 },
    gd: [
      ['a', 'pin 0 adj 50000'], ['dx1', 'cos wd2 2700000'], ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'],
      ['dy1', 'sin hd2 2700000'], ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'],
      ['iwd2', '*/ wd2 a 50000'], ['ihd2', '*/ hd2 a 50000'],
      ['sdx1', '*/ iwd2 92388 100000'], ['sdx2', '*/ iwd2 38268 100000'], ['sdy1', '*/ ihd2 92388 100000'], ['sdy2', '*/ ihd2 38268 100000'],
      ['sx1', '+- hc 0 sdx1'], ['sx2', '+- hc 0 sdx2'], ['sx3', '+- hc sdx2 0'], ['sx4', '+- hc sdx1 0'],
      ['sy1', '+- vc 0 sdy1'], ['sy2', '+- vc 0 sdy2'], ['sy3', '+- vc sdy2 0'], ['sy4', '+- vc sdy1 0'],
    ],
    paths: [{ cmds: ['M l,vc', 'L sx1,sy2', 'L x1,y1', 'L sx2,sy1', 'L hc,t', 'L sx3,sy1', 'L x2,y1', 'L sx4,sy2', 'L r,vc', 'L sx4,sy3', 'L x2,y2', 'L sx3,sy4', 'L hc,b', 'L sx2,sy4', 'L x1,y2', 'L sx1,sy3', 'Z'] }],
  },

  // ---- Arrows ----
  upDownArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 50000 h ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['y2', '*/ ss a2 100000'], ['y3', '+- b 0 y2'], ['dx1', '*/ w a1 200000'], ['x1', '+- hc 0 dx1'], ['x2', '+- hc dx1 0'],
    ],
    paths: [{ cmds: ['M l,y2', 'L hc,t', 'L r,y2', 'L x2,y2', 'L x2,y3', 'L r,y3', 'L hc,b', 'L l,y3', 'L x1,y3', 'L x1,y2', 'Z'] }],
  },
  notchedRightArrow: {
    av: { adj1: 50000, adj2: 50000 },
    gd: [
      ['maxAdj2', '*/ 100000 w ss'], ['a1', 'pin 0 adj1 100000'], ['a2', 'pin 0 adj2 maxAdj2'],
      ['dx2', '*/ ss a2 100000'], ['x2', '+- r 0 dx2'], ['dy1', '*/ h a1 200000'], ['y1', '+- vc 0 dy1'], ['y2', '+- vc dy1 0'],
      ['x1', '*/ dy1 dx2 hd2'],
    ],
    paths: [{ cmds: ['M l,y1', 'L x2,y1', 'L x2,t', 'L r,vc', 'L x2,b', 'L x2,y2', 'L l,y2', 'L x1,vc', 'Z'] }],
  },

  // ---- Snipped rectangles ----
  snip1Rect: {
    av: { adj: 16667 },
    gd: [['a', 'pin 0 adj 50000'], ['dx1', '*/ ss a 100000'], ['x1', '+- r 0 dx1']],
    paths: [{ cmds: ['M l,t', 'L x1,t', 'L r,dx1', 'L r,b', 'L l,b', 'Z'] }],
  },
  snip2SameRect: {
    av: { adj1: 16667, adj2: 0 },
    gd: [
      ['a1', 'pin 0 adj1 50000'], ['a2', 'pin 0 adj2 50000'], ['tx1', '*/ ss a1 100000'], ['tx2', '+- r 0 tx1'],
      ['bx1', '*/ ss a2 100000'], ['bx2', '+- r 0 bx1'], ['by1', '+- b 0 bx1'],
    ],
    paths: [{ cmds: ['M tx1,t', 'L tx2,t', 'L r,tx1', 'L r,by1', 'L bx2,b', 'L bx1,b', 'L l,by1', 'L l,tx1', 'Z'] }],
  },
  snip2DiagRect: {
    av: { adj1: 0, adj2: 16667 },
    gd: [
      ['a1', 'pin 0 adj1 50000'], ['a2', 'pin 0 adj2 50000'], ['lx1', '*/ ss a1 100000'], ['lx2', '+- r 0 lx1'], ['ly1', '+- b 0 lx1'],
      ['rx1', '*/ ss a2 100000'], ['rx2', '+- r 0 rx1'], ['ry1', '+- b 0 rx1'],
    ],
    paths: [{ cmds: ['M lx1,t', 'L rx2,t', 'L r,rx1', 'L r,ly1', 'L lx2,b', 'L rx1,b', 'L l,ry1', 'L l,lx1', 'Z'] }],
  },
  snipRoundRect: {
    av: { adj1: 16667, adj2: 16667 },
    gd: [['a1', 'pin 0 adj1 50000'], ['a2', 'pin 0 adj2 50000'], ['x1', '*/ ss a1 100000'], ['dx2', '*/ ss a2 100000'], ['x2', '+- r 0 dx2']],
    paths: [{ cmds: ['M x1,t', 'L x2,t', 'L r,dx2', 'L r,b', 'L l,b', 'L l,x1', 'A x1,x1 cd2,cd4', 'Z'] }],
  },

  // ---- Callouts ----
  wedgeRectCallout: {
    av: { adj1: -20833, adj2: 62500 },
    gd: CALLOUT_GUIDES,
    paths: [{ cmds: ['M l,t', 'L x1,t', 'L xt,yt', 'L x2,t', 'L r,t', 'L r,y1', 'L xr,yr', 'L r,y2', 'L r,b', 'L x2,b', 'L xb,yb', 'L x1,b', 'L l,b', 'L l,y2', 'L xl,yl', 'L l,y1', 'Z'] }],
  },
  wedgeRoundRectCallout: {
    av: { adj1: -20833, adj2: 62500, adj3: 16667 },
    gd: [...CALLOUT_GUIDES, ['u1', '*/ ss adj3 100000'], ['u2', '+- r 0 u1'], ['v2', '+- b 0 u1']],
    paths: [{ cmds: [
      'M l,u1', 'A u1,u1 cd2,cd4', 'L x1,t', 'L xt,yt', 'L x2,t', 'L u2,t', 'A u1,u1 3cd4,cd4', 'L r,y1', 'L xr,yr', 'L r,y2', 'L r,v2',
      'A u1,u1 0,cd4', 'L x2,b', 'L xb,yb', 'L x1,b', 'L u1,b', 'A u1,u1 cd4,cd4', 'L l,y2', 'L xl,yl', 'L l,y1', 'Z',
    ] }],
  },
  wedgeEllipseCallout: {
    av: { adj1: -20833, adj2: 62500 },
    gd: [
      ['dxPos', '*/ w adj1 100000'], ['dyPos', '*/ h adj2 100000'], ['xPos', '+- hc dxPos 0'], ['yPos', '+- vc dyPos 0'],
      ['sdx', '*/ dxPos h 1'], ['sdy', '*/ dyPos w 1'], ['pang', 'at2 sdx sdy'],
      ['stAng', '+- pang 660000 0'], ['enAng', '+- pang 0 660000'],
      ['dx1', 'cos wd2 stAng'], ['dy1', 'sin hd2 stAng'], ['x1', '+- hc dx1 0'], ['y1', '+- vc dy1 0'],
      ['dx2', 'cos wd2 enAng'], ['dy2', 'sin hd2 enAng'], ['x2', '+- hc dx2 0'], ['y2', '+- vc dy2 0'],
      ['stAng1', 'at2 dx1 dy1'], ['enAng1', 'at2 dx2 dy2'], ['swAng1', '+- enAng1 0 stAng1'], ['swAng2', '+- swAng1 21600000 0'],
      ['swAng', '?: swAng1 swAng1 swAng2'],
    ],
    paths: [{ cmds: ['M xPos,yPos', 'L x1,y1', 'A wd2,hd2 stAng1,swAng', 'Z'] }],
  },

  // ---- Brackets and braces (an open outline; the fill is the same outline closed) ----
  leftBracket: {
    av: { adj: 8333 },
    gd: [['maxAdj', '*/ 50000 h ss'], ['a', 'pin 0 adj maxAdj'], ['y1', '*/ ss a 100000']],
    paths: [
      { stroke: false, cmds: ['M r,b', 'A w,y1 cd4,cd4', 'L l,y1', 'A w,y1 cd2,cd4', 'Z'] },
      { fill: 'none', cmds: ['M r,b', 'A w,y1 cd4,cd4', 'L l,y1', 'A w,y1 cd2,cd4'] },
    ],
  },
  rightBracket: {
    av: { adj: 8333 },
    gd: [['maxAdj', '*/ 50000 h ss'], ['a', 'pin 0 adj maxAdj'], ['y1', '*/ ss a 100000'], ['y2', '+- b 0 y1']],
    paths: [
      { stroke: false, cmds: ['M l,t', 'A w,y1 3cd4,cd4', 'L r,y2', 'A w,y1 0,cd4', 'Z'] },
      { fill: 'none', cmds: ['M l,t', 'A w,y1 3cd4,cd4', 'L r,y2', 'A w,y1 0,cd4'] },
    ],
  },
  bracketPair: {
    av: { adj: 16667 },
    gd: [['a', 'pin 0 adj 50000'], ['x1', '*/ ss a 100000'], ['x2', '+- r 0 x1'], ['y2', '+- b 0 x1']],
    paths: [
      { stroke: false, cmds: ['M l,x1', 'A x1,x1 cd2,cd4', 'L x2,t', 'A x1,x1 3cd4,cd4', 'L r,y2', 'A x1,x1 0,cd4', 'L x1,b', 'A x1,x1 cd4,cd4', 'Z'] },
      { fill: 'none', cmds: ['M x1,b', 'A x1,x1 cd4,cd4', 'L l,x1', 'A x1,x1 cd2,cd4', 'M x2,t', 'A x1,x1 3cd4,cd4', 'L r,y2', 'A x1,x1 0,cd4'] },
    ],
  },
  bracePair: {
    av: { adj: 8333 },
    gd: [
      ['a', 'pin 0 adj 25000'], ['x1', '*/ ss a 100000'], ['x2', '*/ ss a 50000'], ['x3', '+- r 0 x2'], ['x4', '+- r 0 x1'],
      ['y2', '+- vc 0 x1'], ['y3', '+- vc x1 0'], ['y4', '+- b 0 x1'],
    ],
    paths: [
      { stroke: false, cmds: [
        'M x2,b', 'A x1,x1 cd4,cd4', 'L x1,y3', 'A x1,x1 0,-5400000', 'A x1,x1 cd4,-5400000', 'L x1,x1', 'A x1,x1 cd2,cd4',
        'L x3,t', 'A x1,x1 3cd4,cd4', 'L x4,y2', 'A x1,x1 cd2,-5400000', 'A x1,x1 3cd4,-5400000', 'L x4,y4', 'A x1,x1 0,cd4', 'Z',
      ] },
      { fill: 'none', cmds: [
        'M x2,b', 'A x1,x1 cd4,cd4', 'L x1,y3', 'A x1,x1 0,-5400000', 'A x1,x1 cd4,-5400000', 'L x1,x1', 'A x1,x1 cd2,cd4',
        'M x3,t', 'A x1,x1 3cd4,cd4', 'L x4,y2', 'A x1,x1 cd2,-5400000', 'A x1,x1 3cd4,-5400000', 'L x4,y4', 'A x1,x1 0,cd4',
      ] },
    ],
  },
  leftBrace: {
    av: { adj1: 8333, adj2: 50000 },
    gd: [
      ['a2', 'pin 0 adj2 100000'], ['q1', '+- 100000 0 a2'], ['q2', 'min q1 a2'], ['q3', '*/ q2 1 2'], ['maxAdj1', '*/ q3 h ss'],
      ['a1', 'pin 0 adj1 maxAdj1'], ['y1', '*/ ss a1 100000'], ['y3', '*/ h a2 100000'], ['y4', '+- y3 y1 0'],
    ],
    paths: [
      { stroke: false, cmds: ['M r,b', 'A wd2,y1 cd4,cd4', 'L hc,y4', 'A wd2,y1 0,-5400000', 'A wd2,y1 cd4,-5400000', 'L hc,y1', 'A wd2,y1 cd2,cd4', 'Z'] },
      { fill: 'none', cmds: ['M r,b', 'A wd2,y1 cd4,cd4', 'L hc,y4', 'A wd2,y1 0,-5400000', 'A wd2,y1 cd4,-5400000', 'L hc,y1', 'A wd2,y1 cd2,cd4'] },
    ],
  },
  rightBrace: {
    av: { adj1: 8333, adj2: 50000 },
    gd: [
      ['a2', 'pin 0 adj2 100000'], ['q1', '+- 100000 0 a2'], ['q2', 'min q1 a2'], ['q3', '*/ q2 1 2'], ['maxAdj1', '*/ q3 h ss'],
      ['a1', 'pin 0 adj1 maxAdj1'], ['y1', '*/ ss a1 100000'], ['y3', '*/ h a2 100000'], ['y2', '+- y3 0 y1'], ['y4', '+- b 0 y1'],
    ],
    paths: [
      { stroke: false, cmds: ['M l,t', 'A wd2,y1 3cd4,cd4', 'L hc,y2', 'A wd2,y1 cd2,-5400000', 'A wd2,y1 3cd4,-5400000', 'L hc,y4', 'A wd2,y1 0,cd4', 'Z'] },
      { fill: 'none', cmds: ['M l,t', 'A wd2,y1 3cd4,cd4', 'L hc,y2', 'A wd2,y1 cd2,-5400000', 'A wd2,y1 3cd4,-5400000', 'L hc,y4', 'A wd2,y1 0,cd4'] },
    ],
  },

  // ---- Flowchart ----
  flowChartDecision: { av: {}, gd: [], paths: [{ w: 2, h: 2, cmds: ['M 0,1', 'L 1,0', 'L 2,1', 'L 1,2', 'Z'] }] },
  flowChartAlternateProcess: {
    av: {},
    gd: [['x1', '*/ ss 1 6'], ['x2', '+- r 0 x1'], ['y2', '+- b 0 x1']],
    paths: [{ cmds: ['M l,x1', 'A x1,x1 cd2,cd4', 'L x2,t', 'A x1,x1 3cd4,cd4', 'L r,y2', 'A x1,x1 0,cd4', 'L x1,b', 'A x1,x1 cd4,cd4', 'Z'] }],
  },
  flowChartTerminator: {
    av: {}, gd: [],
    paths: [{ w: 21600, h: 21600, cmds: ['M 3475,0', 'L 18125,0', 'A 3475,10800 3cd4,cd2', 'L 3475,21600', 'A 3475,10800 cd4,cd2', 'Z'] }],
  },
  flowChartInputOutput: { av: {}, gd: [], paths: [{ w: 5, h: 5, cmds: ['M 0,5', 'L 1,0', 'L 5,0', 'L 4,5', 'Z'] }] },
  flowChartPreparation: { av: {}, gd: [], paths: [{ w: 10, h: 10, cmds: ['M 0,5', 'L 2,0', 'L 8,0', 'L 10,5', 'L 8,10', 'L 2,10', 'Z'] }] },
  flowChartManualInput: { av: {}, gd: [], paths: [{ w: 5, h: 5, cmds: ['M 0,1', 'L 5,0', 'L 5,5', 'L 0,5', 'Z'] }] },
  flowChartManualOperation: { av: {}, gd: [], paths: [{ w: 5, h: 5, cmds: ['M 0,0', 'L 5,0', 'L 4,5', 'L 1,5', 'Z'] }] },
  flowChartMerge: { av: {}, gd: [], paths: [{ w: 2, h: 2, cmds: ['M 0,0', 'L 2,0', 'L 1,2', 'Z'] }] },
  flowChartExtract: { av: {}, gd: [], paths: [{ w: 2, h: 2, cmds: ['M 0,2', 'L 1,0', 'L 2,2', 'Z'] }] },
  flowChartOffpageConnector: { av: {}, gd: [], paths: [{ w: 10, h: 10, cmds: ['M 0,0', 'L 10,0', 'L 10,8', 'L 5,10', 'L 0,8', 'Z'] }] },
  flowChartDocument: {
    av: {}, gd: [],
    paths: [{ w: 21600, h: 21600, cmds: ['M 0,0', 'L 21600,0', 'L 21600,17322', 'C 10800,17322 10800,23922 0,20172', 'Z'] }],
  },
  flowChartDelay: { av: {}, gd: [], paths: [{ cmds: ['M l,t', 'L hc,t', 'A wd2,hd2 3cd4,cd2', 'L l,b', 'Z'] }] },
  flowChartPredefinedProcess: {
    av: {}, gd: [],
    paths: [
      { stroke: false, w: 1, h: 1, cmds: ['M 0,0', 'L 1,0', 'L 1,1', 'L 0,1', 'Z'] },
      { fill: 'none', w: 8, h: 1, cmds: ['M 1,0', 'L 1,1', 'M 7,0', 'L 7,1'] },
      { fill: 'none', w: 1, h: 1, cmds: ['M 0,0', 'L 1,0', 'L 1,1', 'L 0,1', 'Z'] },
    ],
  },

  // ---- Curved connectors ----
  curvedConnector2: { av: {}, gd: [], paths: [{ fill: 'none', cmds: ['M l,t', 'C wd2,t r,hd2 r,b'] }] },
  curvedConnector3: {
    av: { adj1: 50000 },
    gd: [['x2', '*/ w adj1 100000'], ['x1', '+/ l x2 2'], ['x3', '+/ r x2 2'], ['y3', '*/ h 3 4']],
    paths: [{ fill: 'none', cmds: ['M l,t', 'C x1,t x2,hd4 x2,vc', 'C x2,y3 x3,b r,b'] }],
  },
};

/** Preset names this module draws. */
export function hasPresetOutline(prst: string | null | undefined): boolean {
  return !!prst && Object.prototype.hasOwnProperty.call(PRESETS, prst);
}

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');

function presetXml(def: PresetDef, overrides: Map<string, string>): string {
  const av = Object.entries(def.av)
    .map(([n, v]) => `<a:gd name="${n}" fmla="${esc(overrides.get(n) ?? `val ${v}`)}"/>`).join('');
  const gd = def.gd.map(([n, f]) => `<a:gd name="${n}" fmla="${esc(f)}"/>`).join('');
  const paths = def.paths.map((p) => {
    const cmds = p.cmds.map((c) => {
      const [op, ...args] = c.split(' ');
      if (op === 'Z') return '<a:close/>';
      if (op === 'A') {
        const [wR, hR] = args[0].split(','), [stAng, swAng] = args[1].split(',');
        return `<a:arcTo wR="${wR}" hR="${hR}" stAng="${stAng}" swAng="${swAng}"/>`;
      }
      const tag = op === 'M' ? 'moveTo' : op === 'C' ? 'cubicBezTo' : op === 'Q' ? 'quadBezTo' : 'lnTo';
      const pts = args.map((pt) => { const [x, y] = pt.split(','); return `<a:pt x="${x}" y="${y}"/>`; }).join('');
      return `<a:${tag}>${pts}</a:${tag}>`;
    }).join('');
    const attrs = (p.fill ? ` fill="${p.fill}"` : '') + (p.stroke === false ? ' stroke="0"' : '') + (p.w ? ` w="${p.w}"` : '') + (p.h ? ` h="${p.h}"` : '');
    return `<a:path${attrs}>${cmds}</a:path>`;
  }).join('');
  return `<a:custGeom><a:avLst>${av}</a:avLst><a:gdLst>${gd}</a:gdLst><a:pathLst>${paths}</a:pathLst></a:custGeom>`;
}

/**
 * Outline of a preset shape as box-fraction paths with flips applied, or
 * undefined when the preset is not one this module draws.
 * `prstGeom` supplies adjust values; `wEmu`/`hEmu` are the shape's extents.
 */
export function presetPaths(
  prst: string | null | undefined,
  prstGeom: ParsedElement | null,
  wEmu: number,
  hEmu: number,
  flipH = false,
  flipV = false,
): CustomPath[] | undefined {
  if (!prst || !hasPresetOutline(prst)) return undefined;
  const overrides = new Map<string, string>();
  const avLst = prstGeom ? getChildByLocalName(prstGeom, 'avLst') : null;
  if (avLst) {
    for (const { name, element } of getChildren(avLst)) {
      if (!name.endsWith('gd')) continue;
      const n = getAttribute(element, 'name');
      const f = getAttribute(element, 'fmla');
      if (n && f) overrides.set(n, f);
    }
  }
  const doc = parseXML(presetXml(PRESETS[prst], overrides));
  const custGeom = getChildByLocalName(doc, 'custGeom');
  if (!custGeom) return undefined;
  // Zero-size boxes (flat connectors) still need a non-zero guide space.
  const paths = parseCustomGeometry(custGeom, wEmu || 1, hEmu || 1, flipH, flipV);
  return paths.length ? paths : undefined;
}
