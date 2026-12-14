import test from 'node:test';
import assert from 'node:assert/strict';
import { googleCellBorders } from '../src/lib/gsheet-borders.js';

test('adjoining formatted cells share a single black table line at 75% zoom', () => {
  const edge = {style:'SOLID',color:'#000000'};
  const boxed = {style:{borders:{left:edge,top:edge,right:edge,bottom:edge}}};
  const cells = {A1:boxed,A2:boxed,B1:boxed,B2:boxed};
  const css = googleCellBorders(cells,{r:2,c:2,r2:2,c2:2},0.75);
  assert.equal(css,'border-right:1px solid #000000;border-bottom:1px solid #000000;');
  assert.match(googleCellBorders(cells,{r:1,c:1,r2:1,c2:1},1),/border-left:1px solid/);
});

test('merged cells inherit their perimeter from edge cells, including blank border-only cells', () => {
  const cells = {
    A1:{raw:'MỤC LỤC',style:{borders:{left:{style:'DASHED',color:'#FF0000'}}}},
    C1:{style:{borders:{right:{style:'DOUBLE',color:'#000000'}}}},
    A2:{style:{borders:{bottom:{style:'SOLID_MEDIUM',color:'#008000'}}}},
  };
  const css = googleCellBorders(cells,{r:1,c:1,r2:2,c2:3},1);
  assert.match(css,/border-right:3px double #000000/);
  assert.match(css,/border-bottom:2px solid #008000/);
  assert.match(css,/border-left:1px dashed #FF0000/);
  assert.equal(googleCellBorders({}, {r:1,c:2,r2:1,c2:2},1),'');
});
