// 檢查每個對應編號都指到存在的單元：node tools/check_units.js
const fs=require('fs'),path=require('path');
eval(fs.readFileSync(path.join(__dirname,'../src/units.js'),'utf8')+';globalThis.X={UNITS,UNIT_MAP,PUBLISHERS,suggestUnits}');
let bad=0,none=[];
for(const k in X.UNIT_MAP){if(X.UNIT_MAP[k].length!==3){bad++;console.log('欄數錯誤',k)}
 for(const p of X.PUBLISHERS){const r=X.suggestUnits(p,k+' x');if(!r.length)none.push(p+' '+k);if(r.some(x=>/undefined/.test(x))){bad++;console.log('編號錯誤',p,k,r)}}}
console.log(Object.keys(X.UNIT_MAP).length+' 個學習內容，錯誤 '+bad+'；沒有對應：'+none.join('、'));
process.exit(bad?1:0);
