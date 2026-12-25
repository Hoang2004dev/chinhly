import test from 'node:test';
import assert from 'node:assert/strict';
import {googleBorders} from '../src/lib/google-borders.js';

test('renders supported Google borders without trusting arbitrary styles',()=>{
 const css=googleBorders({top:{style:'SOLID',color:{red:0,green:0,blue:0}},right:{style:'DASHED',colorStyle:{rgbColor:{red:1}}},bottom:{style:'NONE'},left:{style:'INVALID'}});
 assert.match(css,/border-top:1px solid rgb\(0,0,0\)/);
 assert.match(css,/border-right:1px dashed rgb\(255,0,0\)/);
 assert.doesNotMatch(css,/border-(bottom|left)/);
});
