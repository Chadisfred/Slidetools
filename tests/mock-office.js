/* A simulated PowerPoint for the test suite. Loaded in place of office.js by tests/run.js.

   Three decks:
     text     (default) two slides of text boxes, a card shape and two tables, with tags
     picture  window.__deck = "picture": one slide exported from tests/fixtures/slide.b64,
              with a rectangle, lines and pictures, for the tools that rebuild a slide.
              With window.__fixture set to the charts export, it also has the two charts.
     live     two slides that keep what they are given, described where it is made

   window.__count counts PowerPoint runs, syncs, slide exports, inserts and deletes, so
   checks can hold each action to a budget. window.__m is the deck, for checks to read. */
window.__count = { runs: 0, syncs: 0, exports: 0, inserts: 0, deletes: 0 };
// The whole file, from window.__file (bytes) when a check sets it. Counts opens and slices.
// window.__inOrder makes it refuse slices asked for out of order, as some hosts may.
window.__fileAsync = function (type, opts, cb) {
  var bytes = window.__file; if (!bytes) { cb({ status: 'failed' }); return; }
  window.__count.fileOpens = (window.__count.fileOpens || 0) + 1;
  var size = opts.sliceSize, count = Math.ceil(bytes.length / size), nextIdx = 0;
  cb({ status: 'succeeded', value: { size: bytes.length, sliceCount: count,
    getSliceAsync: function (i, done) { setTimeout(function () {
      if (window.__inOrder && i !== nextIdx) { done({ status: 'failed' }); return; }
      nextIdx = i + 1; window.__count.slices = (window.__count.slices || 0) + 1;
      done({ status: 'succeeded', value: { data: bytes.slice(i * size, (i + 1) * size) } }); }, 0); },
    closeAsync: function (f) { if (f) f({ status: 'succeeded' }); } } });
};
// The parts PowerPoint gives every shape, whatever its type. A shape without text says so when asked for its text frame
window.__parts = function (type) {
  var text = { text: '', font: { load: function () {} }, load: function () {}, getSubstring: function () { return text; } }, frame = { isNullObject: false, hasText: false, textRange: text, load: function () {} };
  return { adjustments: { count: 0, load: function () {}, set: function () {} }, textFrame: frame, getTextFrameOrNullObject: function () { return /^(Image|Line|Table|Chart)$/.test(type) ? window.__noText() : frame; },
    fill: { type: 'NoFill', foregroundColor: '', transparency: 0, load: function () {}, setSolidColor: function (c) { this.type = 'Solid'; this.foregroundColor = String(c).toUpperCase(); }, clear: function () { this.type = 'NoFill'; this.foregroundColor = ''; } },
    lineFormat: { visible: false, color: '#000000', weight: 0.75, dashStyle: 'Solid', style: 'Single', transparency: 0, load: function () {} } };
};
window.__kinds = { rectangle: 'Rectangle', roundRectangle: 'RoundRectangle' };
// A deck without tables refuses one the way PowerPoint refuses a call
window.__noTable = function () { var e = new Error('GeneralException'); e.code = 'GeneralException'; throw e; };
window.__noText = function () { return { isNullObject: true, load: function () {} }; };
window.__fixture = window.__fixture || (window.__fx && (window.__deck === "picture" ? window.__fx.slide : window.__fx.theme));
if (window.__deck === "picture") (function(){
  var shapes=[], M=window.__m={inserted:[],deleted:[],sel:[],slides:[]};
  function sh(id,type,name,l,t,w,h,extra){ var s=Object.assign({id:id,type:type,name:name,left:l,top:t,width:w,height:h,tags:tagsColl({}),load:function(){}},window.__parts(type),extra||{}); shapes.push(s); return s; }
  sh('rect','GeometricShape','Rectangle 1',50,50,144,72);
  sh('vline','Line','Straight Connector 2',300,50,0,144);
  sh('hline','Line','Straight Connector 3',300,250,72,0);
  sh('dline','Line','Straight Connector 4',400,50,72,54);
  sh('pic','Image','Photo',100,100,200,100);
  sh('pic2','Image','Cropped photo',100,300,200,100);
  sh('ph','Placeholder','Picture Placeholder 2',500,100,150,150,{placeholderFormat:{containedType:'Image',load:function(){}}});
  if (window.__fx && window.__fixture === window.__fx.charts) { sh('chart1','Chart','Chart 1',36,108,432,324,{tags:tagsColl(M.chartTags={})}); sh('chart2','Chart','Chart 2',504,108,396,324,{tags:tagsColl({})}); }
  M.shapes=shapes; M.byId=function(id){ return shapes.filter(function(s){return s.id===id;})[0]; };
  function slide(id){ return {id:id, slideMaster:{id:'m1',load:function(){}}, shapes:{items:[],load:function(){},addGeometricShape:function(kind,b){ return sh('new'+shapes.length,'GeometricShape','',b.left,b.top,b.width,b.height); },addTable:window.__noTable}, setSelectedShapes:function(ids){ M.selectedAfter=ids; }, exportAsBase64:function(){ window.__count.exports++; return {value:window.__fixture}; }, delete:function(){ window.__count.deletes++; M.deleted.push(id); M.slides=M.slides.filter(function(x){return x.id!==id;}); }}; }
  M.slides=[slide('s1'),slide('s2')];
  function coll(items){ return { items:items, load:function(){}, getItemAt:function(i){ return items[i]; } }; }
  var presTags=window.__tags||{}; M.presTags=presTags; function tagsColl(store){ return { add:function(k,v){store[k.toUpperCase()]=String(v);}, delete:function(k){delete store[k.toUpperCase()];}, getItemOrNullObject:function(k){ var K=k.toUpperCase(); return { isNullObject:!(K in store), value:store[K], load:function(){} }; } }; }
  window.PowerPoint={ GeometricShapeType:window.__kinds, run:function(task){ var ctx={ presentation:{ tags:tagsColl(presTags), pageSetup:{slideWidth:960,slideHeight:540,load:function(){}},
      slides:{ get items(){return M.slides;}, load:function(){}, getItem:function(id){ return M.slides.filter(function(s){return s.id===id;})[0]; } },
      getSelectedShapes:function(){ return coll(M.sel.map(M.byId)); }, getSelectedTextRangeOrNullObject:window.__noText,
      getSelectedSlides:function(){ return coll([M.slides[0]]); },
      setSelectedSlides:function(ids){ M.selSlide=ids[0]; },
      insertSlidesFromBase64:function(b64,opt){ window.__count.inserts++; M.inserted.push({b64:b64,opt:opt}); window.__fixture=b64; var i=M.slides.map(function(s){return s.id;}).indexOf(opt.targetSlideId); M.slides.splice(i+1,0,slide('new'+M.inserted.length)); } },
      sync:function(){ return Promise.resolve(); } };
    return Promise.resolve().then(function(){ return task(ctx); }); } };
  window.Office={ HostType:{PowerPoint:'PowerPoint'}, EventType:{DocumentSelectionChanged:'x'}, FileType:{Compressed:'compressed'},
    context:{ requirements:{isSetSupported:function(n,v){return parseInt(v.split('.')[1],10)<=10;}}, document:{addHandlerAsync:function(){}, getFileAsync:window.__fileAsync}, officeTheme:{bodyBackgroundColor:'#ffffff'} },
    onReady:function(cb){ setTimeout(function(){cb({host:'PowerPoint'});},50); } };
})(); else (function(){
(function(){
  var PROPS=['name','size','color','bold','italic','underline','allCaps','smallCaps','strikethrough','superscript','subscript'];
  var nextId=100;
  function tagsColl(store){ return { add:function(k,v){store[k.toUpperCase()]=String(v);}, delete:function(k){delete store[k.toUpperCase()];},
    getItemOrNullObject:function(k){ var K=k.toUpperCase(); return { isNullObject:!(K in store), value:store[K], load:function(){} }; } }; }
  function mkText(runs){ var chars=[]; runs.forEach(function(r){ r[0].split('').forEach(function(ch){ chars.push({ch:ch,font:Object.assign({name:'Segoe UI',size:14,color:'#333333',bold:false,italic:false,underline:'None',allCaps:false,smallCaps:false,strikethrough:false,superscript:false,subscript:false},r[1]||{})}); }); }); return chars; }
  function shape(type, runs){ var s={id:String(nextId++),type:type,chars:mkText(runs),tagStore:{},load:function(){}}; s.tags=tagsColl(s.tagStore);
    s.textFrame=frame(s); s.getTextFrameOrNullObject=function(){return s.textFrame;}; return s; }
  function frame(s){ return { get hasText(){return s.chars.length>0;}, isNullObject:false, load:function(){}, get textRange(){ return R(s,0,s.chars.length); }, getParentShape:function(){return s;} }; }
  function R(s,start,len){ var r={ load:function(){}, start:start, get length(){return len;}, get text(){ return s.chars.slice(start,start+len).map(function(c){return c.ch;}).join(''); },
      getSubstring:function(a,l){ return R(s,start+a,l); }, getParentTextFrame:function(){ return frame(s); }, setSelected:function(){ M.sel={shapes:[s.id],text:{id:s.id,start:start,len:len}}; }, isNullObject:false };
    var font={load:function(){}}; PROPS.forEach(function(p){ Object.defineProperty(font,p,{ get:function(){ var cs=s.chars.slice(start,start+len); if(!cs.length) return null; var v=cs[0].font[p]; return cs.every(function(c){return c.font[p]===v;})?v:null; },
      set:function(v){ s.chars.slice(start,start+len).forEach(function(c){ c.font[p]= p==='color'?String(v).toUpperCase():v; }); } }); });
    r.font=font; return r; }
  var slides=[];
  function slide(shapes){ var sl={id:'s'+(slides.length+1),shapesArr:shapes}; sl.shapes={ get items(){return sl.shapesArr;}, load:function(){}, getItem:function(id){ return sl.shapesArr.filter(function(x){return x.id===id;})[0]; } }; slides.push(sl); return sl; }
  var presTags=window.__tags||{};
  var M=window.__m={slides:slides, slide:slide, shape:shape, sel:{shapes:[],text:null}, presTags:presTags, byId:function(id){ var f; slides.forEach(function(sl){ sl.shapesArr.forEach(function(x){ if(x.id===id) f=x; }); }); return f; },
    font:function(id,start,len){ var s=M.byId(id); return R(s,start||0,len===undefined?s.chars.length:len).font; } };
  function coll(items){ return { items:items, load:function(){} }; }
  window.PowerPoint={ GeometricShapeType:window.__kinds, run:function(task){ var ctx={ presentation:{ tags:tagsColl(presTags), pageSetup:{slideWidth:960,slideHeight:540,load:function(){}},
      slides:{ get items(){return slides;}, load:function(){}, getItem:function(id){ return slides.filter(function(x){return x.id===id;})[0]; }, getItemOrNullObject:function(id){ return slides.filter(function(x){return x.id===id;})[0] || { isNullObject:true, load:function(){} }; } },
      getSelectedShapes:function(){ return coll(M.sel.shapes.map(M.byId)); },
      getSelectedSlides:function(){ return coll([slides.filter(function(x){return x.id===(M.selSlide||"s1");})[0]]); },
      setSelectedSlides:function(ids){ M.selSlide=ids[0]; },
      getSelectedTextRangeOrNullObject:function(){ var t=M.sel.text; if(!t) return {isNullObject:true,load:function(){}}; return R(M.byId(t.id),t.start,t.len); } },
      sync:function(){ return Promise.resolve(); } };
    return Promise.resolve().then(function(){ return task(ctx); }); } };
  window.Office={ HostType:{PowerPoint:'PowerPoint'}, EventType:{DocumentSelectionChanged:'x'}, FileType:{Compressed:'compressed'},
    context:{ requirements:{isSetSupported:function(n,v){return parseInt(v.split('.')[1],10)<=10;}}, document:{addHandlerAsync:function(){}, getFileAsync:window.__fileAsync}, officeTheme:{bodyBackgroundColor:'#ffffff'} },
    onReady:function(cb){ setTimeout(function(){cb({host:'PowerPoint'});},50); } };
  // Deck
  var T={name:'Segoe UI',size:28,bold:true,color:'#0071E3'};
  slide([ shape('TextBox',[['Quarterly results',T]]), shape('Placeholder',[['Revenue grew. ',{}],['Profit',{bold:true}],[' up.\rNext line',{}]]) ]);
  slide([ shape('TextBox',[['Next steps',T]]), shape('GeometricShape',[['Green heading',Object.assign({},T,{color:'#00A651'})]]), {id:'pic',type:'Image',load:function(){},tags:tagsColl({}),getTextFrameOrNullObject:function(){return {isNullObject:true,load:function(){}};}} ]);
})();
(function(){
  var M=window.__m;
  M.slides.forEach(function(sl){
    sl.setSelectedShapes=function(ids){ M.sel={shapes:ids,text:null}; M.selSlide=sl.id; };
    sl.shapesArr.forEach(function(s){
      if (s.type==='Image') return;
      s.width=200; s.height=100;
      s.fill={type:'NoFill',foregroundColor:'',transparency:0,load:function(){},setSolidColor:function(c){this.type='Solid';this.foregroundColor=String(c).toUpperCase();},clear:function(){this.type='NoFill';this.foregroundColor='';}};
      s.lineFormat={visible:false,color:'#000000',weight:0.75,dashStyle:'Solid',style:'Single',transparency:0,load:function(){}};
      var base=s.textFrame;
      var tf={isNullObject:false,load:function(){},get hasText(){return s.chars.length>0;},get textRange(){return base.textRange;},
        leftMargin:7.2,rightMargin:7.2,topMargin:3.6,bottomMargin:3.6,verticalAlignment:'Top',autoSizeSetting:'AutoSizeNone',wordWrap:true,getParentShape:function(){return s;}};
      s.textFrame=tf; s.getTextFrameOrNullObject=function(){return tf;};
      if (s.type==='GeometricShape'){ s.adjVal=0.2; s.adjustments={count:1,load:function(){},set:function(i,v){s.adjVal=v;},get:function(){return {get value(){return s.adjVal;}};}}; }
      else s.adjustments={count:0,load:function(){}};
    });
  });
  function card(id){ var s=M.byId(id); s.fill.setSolidColor('#0071E3'); s.lineFormat.visible=true; s.lineFormat.color='#003366'; s.lineFormat.weight=2; }
  card('103'); card('101');
})();
(function(){
  var M=window.__m;
  // Third slide with a copy of the blue card and a picture, and positions for everything
  var sl=M.slide([M.shape('GeometricShape',[['Card',{}]]), M.shape('TextBox',[['Plain',{}]])]);
  sl.setSelectedShapes=function(ids){ M.sel={shapes:ids,text:null}; M.selSlide=sl.id; };
  sl.shapesArr.forEach(function(s){
    s.width=200; s.height=100;
    s.fill={type:'NoFill',foregroundColor:'',transparency:0,load:function(){},setSolidColor:function(c){this.type='Solid';this.foregroundColor=String(c).toUpperCase();},clear:function(){}};
    s.lineFormat={visible:false,color:'#000000',weight:0.75,dashStyle:'Solid',style:'Single',transparency:0,load:function(){}};
    var tf={isNullObject:false,load:function(){},hasText:false,leftMargin:7.2,rightMargin:7.2,topMargin:3.6,bottomMargin:3.6,verticalAlignment:'Top',autoSizeSetting:'AutoSizeNone',wordWrap:true};
    s.textFrame=tf; s.getTextFrameOrNullObject=function(){return tf;}; s.adjustments={count:0,load:function(){}};
  });
  var c=sl.shapesArr[0]; c.fill.setSolidColor('#0071E3'); c.lineFormat.visible=true; c.lineFormat.color='#003366'; c.lineFormat.weight=2;
  var pic=M.byId('pic'); pic.width=50; pic.height=50;
  var k=0; M.slides.forEach(function(sl){ sl.shapesArr.forEach(function(s){ s.left=10+k*5; s.top=20+k*3; k++; }); });
})();
(function(){
  var M = window.__m;
  function tagsColl(store){ return { add:function(k,v){store[k.toUpperCase()]=String(v);}, delete:function(k){delete store[k.toUpperCase()];},
    getItemOrNullObject:function(k){ var K=k.toUpperCase(); return { isNullObject:!(K in store), value:store[K], load:function(){} }; } }; }
  function edge(){ return {}; }
  function mkTable(values, merged){
    var t = { values: values, get rowCount(){ return this.values.length; }, get columnCount(){ return this.values[0].length; }, load:function(){}, styleSettings:{}, cells:[] };
    for (var r=0;r<values.length;r++){ t.cells.push([]); for (var c=0;c<values[0].length;c++) (function(r,c){
      var cell = { borders:{top:edge(),bottom:edge(),left:edge(),right:edge()}, font:{}, margins:{}, fill:{ type:'None', setSolidColor:function(x){this.type='Solid';this.color=String(x).toUpperCase();}, clear:function(){this.type='NoFill';this.color=null;} } };
      Object.defineProperty(cell,'text',{ get:function(){ return t.values[r][c]; }, set:function(v){ t.values[r][c]=v; } });
      t.cells[r].push(cell); })(r,c); }
    t.getCellOrNullObject = function(r,c){ return t.cells[r][c]; };
    t.getMergedAreas = function(){ return { items: merged||[], load:function(){} }; };
    return t;
  }
  function mkShape(id, values, merged){ var store={}; var t=mkTable(values, merged); return { id:id, type:'Table', load:function(){}, tags:tagsColl(store), tagStore:store, table:t, getTable:function(){ return t; }, left:0, top:0, width:400, height:200 }; }
  var V = [["Year","Workstream","Initiative","Budget"],
    ["2026","Marketing","Full asset package","100"],["","","Commercialization materials","50"],["","","Campaign assets","20"],["","","IBS","10"],["","","Completed market assessment","5"],
    ["","Product","Packaging die lines","7"],["","","UL Certifications","3"],["","","Total (2026)","195"],
    ["2027","Marketing","Lowe's one roof media","40"],["","","Paid social","30"],["","","Commercialization","20"],["","","Total (2027)","90"]];
  M.slides[0].shapesArr.push(mkShape('tbl', V, [{rowIndex:6,columnIndex:1,rowCount:2,columnCount:1}]));
  M.slides[1].shapesArr.push(mkShape('tbl2', [["Year","Workstream","Initiative","Budget"],["2026","Marketing","A","1"],["2026","Marketing","B","2"],["2026","Product","C","3"],["2026","Product","Total (2026)","6"],["2027","Marketing","D","4"]]));
  M.slides.forEach(function(sl){ sl.shapes.addTable = function(rows, cols, opts){ M.lastAddTable = { rows: rows, cols: cols, opts: opts }; var sh = mkShape('new'+rows+'x'+cols, opts.values); sl.shapesArr.push(sh); return sh; }; });
})();
(function(){
  // Failure simulation: a refused value makes the next sync fail, like PowerPoint's InvalidArgument
  window.__bad = false;
  var run = PowerPoint.run;
  PowerPoint.run = function (task) { return run(function (ctx) { ctx.sync = function () { if (window.__bad) { window.__bad = false; var e = new Error('bad'); e.code = 'InvalidArgument'; return Promise.reject(e); } return Promise.resolve(); }; return task(ctx); }); };
  var M = window.__m;
  M.slides.forEach(function (sl) {
    var add = sl.shapes.addTable;
    sl.shapes.addTable = function (rows, cols, opts) {
      if (window.__rejectSpecific && opts.specificCellProperties) window.__bad = true;
      var sh = add(rows, cols, opts);
      sh.table.cells.forEach(function (row) { row.forEach(function (cell) {
        var m = {}; ['left','right','top','bottom'].forEach(function (k) { Object.defineProperty(m, k, { set: function (v) { if (window.__rejectPadding) window.__bad = true; this['_' + k] = v; }, get: function () { return this['_' + k]; } }); });
        cell.margins = m;
      }); });
      return sh;
    };
  });
})();
(function(){
  var M = window.__m;
  function patch(sh, sl) {
    if (!sh.table || sh.table.columns) return sh;
    var t = sh.table; t.colW = t.values[0].map(function(){ return 100; }); t.rowH = t.values.map(function(){ return 20; });
    t.columns = { getItemAt: function (c) { var o = { load: function () {} }; Object.defineProperty(o, 'width', { set: function (v) { t.colW[c] = v; }, get: function () { return t.colW[c]; } }); return o; } };
    t.rows = { getItemAt: function (r) { var o = { load: function () {} };
      Object.defineProperty(o, 'height', { set: function (v) { t.rowH[r] = v; }, get: function () { return t.rowH[r]; } });
      Object.defineProperty(o, 'currentHeight', { get: function () { var need = 0; t.values[r].forEach(function (v, c) { var lines = Math.max(1, Math.ceil((String(v).length * 6.5 + 7.2) / t.colW[c])); need = Math.max(need, lines * 14.4 + 7.2); }); return Math.max(t.rowH[r], need); } });
      return o; } };
    sh.delete = function () { sl.shapesArr = sl.shapesArr.filter(function (x) { return x !== sh; }); M.deleted = (M.deleted || []).concat(sh.id); };
    return sh;
  }
  M.slides.forEach(function (sl) {
    sl.shapesArr.forEach(function (sh) { patch(sh, sl); });
    var add = sl.shapes.addTable;
    sl.shapes.addTable = function (rows, cols, opts) { return patch(add(rows, cols, opts), sl); };
  });
})();
(function(){
  var M = window.__m;
  M.slides.forEach(function (sl) {
    sl.shapes.getItemOrNullObject = function (id) { var f = sl.shapesArr.filter(function (x) { return x.id === id; })[0]; return f || { isNullObject: true, load: function () {} }; };
    // Like PowerPoint: deleting a shape leaves nothing selected
    var add = sl.shapes.addTable;
    sl.shapes.addTable = function (r, c, o) { var sh = add(r, c, o); var del = sh.delete; sh.delete = function () { del(); M.sel = { shapes: [], text: null }; }; return sh; };
  });
})();

(function(){
  // Theme colours as PowerPoint reports them, and exports of the Office theme with template colours
  var map={Dark1:'#000000',Light1:'#FFFFFF',Dark2:'#44546A',Light2:'#E7E6E6',Accent1:'#4472C4',Accent2:'#ED7D31',Accent3:'#A5A5A5',Accent4:'#FFC000',Accent5:'#5B9BD5',Accent6:'#70AD47'};
  window.__m.slides.forEach(function(sl){ sl.shapesArr.forEach(function(s){ var p=window.__parts(s.type); Object.keys(p).forEach(function(k){ if (!(k in s)) s[k]=p[k]; }); if (s.type==='Placeholder') s.placeholderFormat={type:'Body',containedType:null,load:function(){}}; });
    sl.shapes.addGeometricShape=function(kind,b){ var s=Object.assign(window.__m.shape('GeometricShape',[]),window.__parts('GeometricShape'),b); sl.shapesArr.push(s); return s; };
    sl.themeColorScheme={getThemeColor:function(k){ return {value:map[k]}; }}; sl.slideMaster={id:'m1',load:function(){}}; sl.exportAsBase64=function(){ window.__count.exports++; return {value:window.__fixture}; }; });
})();

})();
(function(){
  // A third deck, window.__deck = "live", for checks that need PowerPoint to keep what it is given.
  // Its slides hold plain rectangles and pictures, exports are written from them and inserts read
  // back into them. Like Office, reading a property that wasn't loaded throws, and an inserted slide
  // gets a new id. window.__live sets faults: api (highest version), swapTurned (a
  // turned shape's frame is reported as you see it), refuse (a method name that fails), onSync (runs at each sync, which waits for what it returns).
  if (window.__deck !== "live") return;
  var L = window.__live = window.__live || {}, n = 0, EMU = 12700, R = function () { return ST.rebuild; };
  var M = window.__m = { slides: [], sel: { slides: [], shapes: [] }, add: function (shapes) { var s = { id: "live" + (++n), shapes: [] }; (shapes || []).forEach(function (x) { s.shapes.push(rect(x, s.shapes)); }); M.slides.push(s); return s; } };
  // A shape id is only unique on its slide, as in PowerPoint
  function rect(o, on) { return Object.assign({ id: String(on.length + 2), type: "GeometricShape", name: "", left: 0, top: 0, width: 72, height: 72, rotation: 0, line: null, text: "", crop: null, media: null, tags: {} }, o); }
  function fail(code) { var e = new Error(code); e.code = code; return e; }
  function refuse(name) { if (L.refuse === name) throw fail("GeneralException"); }
  function xml(s) {
    var S = R().shapes;
    return '<p:sld xmlns:p="' + R().NS_P + '" xmlns:a="' + R().NS_A + '" xmlns:r="' + R().NS_R_DOC + '"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + s.shapes.map(function (x, i) {
      var b = { x: x.left, y: x.top, w: x.width, h: x.height };
      if (x.type === "Image") {
        var c = x.crop, src = c ? '<a:srcRect l="' + Math.round(c.l * 1e5) + '" t="' + Math.round(c.t * 1e5) + '" r="' + Math.round(c.r * 1e5) + '" b="' + Math.round(c.b * 1e5) + '"/>' : "";
        return S.picture(i + 2, x.name, b, "rIdP" + i).replace("<a:stretch>", src + "<a:stretch>");
      }
      return S.sp(i + 2, x.name, b, { rot: x.rotation ? x.rotation * 60000 : 0, line: x.line ? { w: x.line.weight, c: R().colourXml(x.line.color) } : null });
    }).join("") + "</p:spTree></p:cSld></p:sld>";
  }
  function write(s) {
    var enc = new TextEncoder(), files = [{ name: "[Content_Types].xml", bytes: enc.encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>') }, { name: "ppt/slides/slide1.xml", bytes: enc.encode(xml(s)) }];
    var rels = s.shapes.map(function (x, i) {
      if (x.type !== "Image") return "";
      files.push({ name: "ppt/media/image" + i + ".png", bytes: x.media });
      return '<Relationship Id="rIdP' + i + '" Type="' + R().NS_R_DOC + '/image" Target="../media/image' + i + '.png"/>';
    }).join("");
    files.push({ name: "ppt/slides/_rels/slide1.xml.rels", bytes: enc.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels + "</Relationships>") });
    return R().bytesToB64(R().writeZip(files));
  }
  function readBack(b64) {
    return ST.zip.readZip(ST.zip.b64ToBytes(b64), function () { return true; }).then(function (files) {
      var get = function (name) { return files.filter(function (f) { return f.name === name; })[0]; };
      var doc = new DOMParser().parseFromString(get("ppt/slides/slide1.xml").text, "application/xml"), rels = R().relations(get("ppt/slides/_rels/slide1.xml.rels").text);
      if (doc.getElementsByTagName("parsererror").length) throw fail("InvalidArgument");
      var tree = doc.getElementsByTagNameNS(R().NS_P, "spTree")[0];
      return Array.prototype.filter.call(tree.childNodes, function (el) { return el.localName === "sp" || el.localName === "pic"; }).map(function (el) {
        var b = R().readBox(el), pic = el.localName === "pic", ln = R().kid(R().kid(el, R().NS_P, "spPr"), R().NS_A, "ln"), rid = pic && el.getElementsByTagNameNS(R().NS_A, "blip")[0].getAttributeNS(R().NS_R_DOC, "embed");
        return rect({ id: R().cNvPr(el).getAttribute("id"), type: pic ? "Image" : "GeometricShape", name: R().cNvPr(el).getAttribute("name"), left: b.left, top: b.top, width: b.width, height: b.height, rotation: b.rot,
          line: ln && ln.getAttribute("w") > 0 ? { weight: ln.getAttribute("w") / EMU, color: "#000000" } : null, crop: pic ? R().readCrop(el) : null,
          media: pic ? get(R().resolvePath("ppt/slides/slide1.xml", rels.filter(function (r) { return r.id === rid; })[0].target)).bytes : null }, []);
      });
    });
  }
  function context() {
    var jobs = [];
    // An object whose props can only be read once loaded and synced
    function proxy(props, get, set, more) {
      var have = {}, o = Object.assign({ load: function (what) {
        String(what).split(",").forEach(function (p) { p = p.trim(); if (props.indexOf(p) < 0) throw fail("InvalidArgument"); jobs.push(function () { have[p] = get(p); }); });
      } }, more);
      props.forEach(function (p) { Object.defineProperty(o, p, { get: function () { if (!(p in have)) throw fail("PropertyNotLoaded"); return have[p]; }, set: function (v) { have[p] = v; jobs.push(function () { set(p, v); }); } }); });
      return o;
    }
    function tags(find) {
      return { add: function (k, v) { jobs.push(function () { find().tags[k.toUpperCase()] = String(v); }); }, delete: function (k) { jobs.push(function () { delete find().tags[k.toUpperCase()]; }); },
        getItemOrNullObject: function (k) { var o = { load: function () { jobs.push(function () { o.value = find().tags[k.toUpperCase()]; o.isNullObject = o.value === undefined; }); } }; return o; } };
    }
    function shape(find) {
      var line = proxy(["visible", "weight", "color"], function (p) { var l = find().line; return p === "visible" ? !!l : l ? l[p] : p === "weight" ? 0 : ""; }, function (p, v) { var s = find(); s.line = s.line || { weight: 1, color: "#000000" }; s.line[p] = v; });
      var o = proxy(["id", "type", "name", "left", "top", "width", "height", "rotation"], function (p) {
        var s = find(), d = (s.width - s.height) / 2;
        if (L.swapTurned && s.rotation === 90) { if (p === "width") return s.height; if (p === "height") return s.width; if (p === "left") return s.left + d; if (p === "top") return s.top - d; }
        return s[p];
      }, function (p, v) { refuse(p); find()[p] = v; }, Object.assign(window.__parts(), { lineFormat: line, tags: tags(find), textFrame: proxy(["hasText"], function () { return !!find().text; }, null, { textRange: Object.defineProperty(window.__parts().textFrame.textRange, "text", { set: function (v) { jobs.push(function () { find().text = v; }); } }) }),
        getTextFrameOrNullObject: window.__noText }));
      // A group (type Group) holds its shapes in shapes
      var inside = null;
      Object.defineProperty(o, "group", { get: function () { inside = inside || { shapes: shapesIn(find) }; return inside; } });
      return o;
    }
    function shapesIn(find, more) {
      return list(function () { return find().shapes; }, shape, Object.assign({ getItem: function (id) { return shape(function () { var s = find().shapes.filter(function (x) { return x.id === id; })[0]; if (!s) throw fail("ItemNotFound"); return s; }); } }, more));
    }
    function list(all, make, more) {
      var items = null;
      var o = Object.assign({ load: function (what) {
        var props = what.split(",").map(function (p) { return p.trim().replace(/^items\//, ""); }).join(",");
        jobs.push(function () { items = all().map(function (x) { return make(function () { return x; }); }); var later = jobs; jobs = []; items.forEach(function (i) { i.load(props); }); jobs.forEach(function (j) { j(); }); jobs = later; });
      } }, more);
      Object.defineProperty(o, "items", { get: function () { if (!items) throw fail("PropertyNotLoaded"); return items; } });
      return o;
    }
    function slide(find) {
      var shapes = shapesIn(find, { addGeometricShape: function (kind, b) { var made = null; jobs.push(function () { refuse("addGeometricShape"); made = rect(b, find().shapes); find().shapes.push(made); }); return shape(function () { return made; }); },
        addTable: window.__noTable });
      return proxy(["id"], function () { return find().id; }, null, { shapes: shapes,
        setSelectedShapes: function (ids) { jobs.push(function () { M.sel.shapes = ids.slice(); }); },
        exportAsBase64: function () { window.__count.exports++; var out = {}; jobs.push(function () { out.value = write(find()); }); return out; },
        delete: function () { jobs.push(function () { refuse("delete"); window.__count.deletes++; var s = find(); M.slides = M.slides.filter(function (x) { return x !== s; }); if (M.sel.slides[0] === s.id) M.sel = { slides: [M.slides[0].id], shapes: [] }; }); } });
    }
    function byId(id) { return function () { var s = M.slides.filter(function (x) { return x.id === id; })[0]; if (!s) throw fail("ItemNotFound"); return s; }; }
    return { presentation: {
      tags: { add: function () {}, getItemOrNullObject: function () { return { isNullObject: true, load: function () {} }; } },
      slides: list(function () { return M.slides; }, slide, { getItem: function (id) { return slide(byId(id)); }, add: function () { jobs.push(function () { refuse("add"); M.add(); }); } }),
      getSelectedSlides: function () { return list(function () { return M.slides.filter(function (s) { return M.sel.slides.indexOf(s.id) >= 0; }); }, slide); },
      getSelectedShapes: function () { return list(function () { return byId(M.sel.slides[0])().shapes.filter(function (s) { return M.sel.shapes.indexOf(s.id) >= 0; }); }, shape); },
      getSelectedTextRangeOrNullObject: window.__noText,
      pageSetup: proxy(["slideWidth", "slideHeight"], function (p) { return p === "slideWidth" ? 960 : 540; }),
      setSelectedSlides: function (ids) { jobs.push(function () { byId(ids[0])(); M.sel = { slides: ids.slice(), shapes: [] }; }); },
      insertSlidesFromBase64: function (b64, o) {
        window.__count.inserts++;
        jobs.push(function () { refuse("insert"); return readBack(b64).then(function (shapes) { M.slides.splice(M.slides.indexOf(byId(o.targetSlideId)()) + 1, 0, { id: "live" + (++n), shapes: shapes }); }); });
      }
    }, sync: function () {
      var now = jobs; jobs = [];
      return now.reduce(function (p, j) { return p.then(j); }, Promise.resolve()).then(function () { return L.onSync && L.onSync(M); });
    } };
  }
  window.PowerPoint = { GeometricShapeType: window.__kinds, run: function (task) { return Promise.resolve().then(function () { return task(context()); }); } };
  Office.context.requirements.isSetSupported = function (name, v) { return name !== "PowerPointApi" || +v.split(".")[1] <= (L.api || 10); };
  Office.context.diagnostics = { host: "PowerPoint", platform: "PC", version: "16.0.19000.20000" };
  M.add([{ name: "Title", left: 40, top: 40, width: 400, height: 60 }, { name: "Photo", type: "Image", left: 100, top: 150, width: 200, height: 100, media: new Uint8Array([1, 2, 3]) }]);
  M.add([{ name: "Turned label", left: 60, top: 60, width: 200, height: 30, rotation: 90, line: { weight: 3, color: "#003366" } }]);
  M.sel = { slides: [M.slides[0].id], shapes: [M.slides[0].shapes[1].id] };
})();
// A window PowerPoint can't open. Checks that need one put their own here
Office.AsyncResultStatus = { Succeeded: "succeeded", Failed: "failed" };
Office.context.ui = { messageParent: function () {}, displayDialogAsync: function (url, o, done) { done({ status: "failed", error: { message: "no windows here" } }); } };
(function(){
  // Counters: every run, and every sync inside it
  var run = PowerPoint.run;
  PowerPoint.run = function (task) {
    window.__count.runs++;
    return run.call(PowerPoint, function (ctx) {
      var sync = ctx.sync;
      ctx.sync = function () { window.__count.syncs++; return sync.apply(ctx, arguments); };
      return task(ctx);
    });
  };
})();

// window.__live (picture deck): a deck that keeps what is placed on it. Every slide has its own file, its shapes are
// read from that file, and moves, tags and deletions go back into the next export, as in PowerPoint. window.__m.cur is
// the slide being shown, __m.sel the ids of the selected shapes, __m.shapesOn(id) the shapes of a slide once read.
if (window.__live && window.__deck === "picture") (function () {
  var M = window.__m, n = 0, work = [], KEEP = "data-mock-tags", KINDS = ["sp", "pic", "grpSp", "cxnSp", "graphicFrame"];
  function part(f) { return /^ppt\/slides\/slide\d+\.xml$/.test(f.name); }
  function parse(text) { return new DOMParser().parseFromString(text, "application/xml"); }
  function tagsOf(store) {
    return { add: function (k, v) { store[k.toUpperCase()] = String(v); }, delete: function (k) { delete store[k.toUpperCase()]; },
      getItemOrNullObject: function (k) { var o = { load: function () {} }; Object.defineProperties(o, { isNullObject: { get: function () { return !(k.toUpperCase() in store); } }, value: { get: function () { return store[k.toUpperCase()]; } } }); return o; } };
  }
  function topLevel(doc) { return ST.rebuild.kids(doc.getElementsByTagNameNS(ST.rebuild.NS_P, "spTree")[0], ST.rebuild.NS_P).filter(function (el) { return KINDS.indexOf(el.localName) >= 0; }); }
  function slide(b64) {
    var s = { id: "live" + (++n), slideMaster: { id: "m1", load: function () {} }, b64: b64 }, items = null;
    function read() {
      return s.reading = s.reading || ST.zip.readZip(ST.zip.b64ToBytes(b64), function (f) { return part({ name: f }); }).then(function (files) {
        items = topLevel(parse(files.filter(part)[0].text)).map(function (el) {
          var c = ST.rebuild.cNvPr(el), b = ST.rebuild.readBox(el) || { left: 0, top: 0, width: 0, height: 0 }, store = JSON.parse(c.getAttribute(KEEP) || "{}");
          return { id: c.getAttribute("id"), name: c.getAttribute("name"), type: el.localName === "pic" ? "Image" : el.localName === "grpSp" ? "Group" : "GeometricShape",
            left: b.left, top: b.top, width: b.width, height: b.height, tagStore: store, tags: tagsOf(store), rotation: b.rot || 0, textFrame: { hasText: !!Array.prototype.some.call(el.getElementsByTagNameNS(ST.rebuild.NS_A, "t"), function (x) { return x.textContent; }), load: function () {} }, load: function () {}, delete: function () { items = items.filter(function (x) { return x !== this; }, this); } };
        });
      });
    }
    s.read = read;
    s.shapes = { get items() { return items || []; }, load: function () { work.push(read()); } };
    s.setSelectedShapes = function (ids) { M.sel = ids; };
    s.delete = function () { window.__count.deletes++; M.slides = M.slides.filter(function (x) { return x !== s; }); };
    s.exportAsBase64 = function () {
      window.__count.exports++;
      var out = {};
      work.push(read().then(function () { return ST.zip.readZip(ST.zip.b64ToBytes(b64), function (f) { return part({ name: f }) ? true : "raw"; }); }).then(function (files) {
        out.value = ST.rebuild.bytesToB64(ST.rebuild.writeZip(files.map(function (f) {
          if (!part(f)) return f;
          var doc = parse(f.text);
          topLevel(doc).forEach(function (el) {
            var c = ST.rebuild.cNvPr(el), it = items.filter(function (x) { return x.id === c.getAttribute("id"); })[0];
            if (!it) { el.parentNode.removeChild(el); return; }
            var was = ST.rebuild.readBox(el);
            if (was && (was.left !== it.left || was.top !== it.top || was.width !== it.width || was.height !== it.height)) ST.rebuild.writeBox(el, it);
            c.setAttribute(KEEP, JSON.stringify(it.tagStore));
          });
          return { name: f.name, bytes: new TextEncoder().encode(new XMLSerializer().serializeToString(doc)) };
        })));
      }));
      return out;
    };
    return s;
  }
  M.slides = [slide(window.__fixture), slide(window.__fixture)];
  M.cur = M.slides[0].id;
  function current() { return M.slides.filter(function (s) { return s.id === M.cur; })[0]; }
  M.shapesOn = function (id) { var s = M.slides.filter(function (x) { return x.id === (id || M.cur); })[0]; return s.read().then(function () { return s.shapes.items; }); };
  M.duplicate = function (id) { var i = M.slides.map(function (s) { return s.id; }).indexOf(id), out = M.slides[i].exportAsBase64(); return Promise.all(work.splice(0)).then(function () { var d = slide(out.value); M.slides.splice(i + 1, 0, d); return d.id; }); };
  window.PowerPoint.run = function (task) {
    window.__count.runs++;
    var ctx = { presentation: { tags: tagsOf(M.presTags),
      slides: { get items() { return M.slides; }, load: function () {}, getItem: function (id) { return M.slides.filter(function (s) { return s.id === id; })[0]; } },
      getSelectedSlides: function () { return { get items() { return [current()].filter(Boolean); }, load: function () {} }; },
      setSelectedSlides: function (ids) { M.cur = ids[0]; M.sel = []; },
      getSelectedShapes: function () { return { get items() { var s = current(); return s ? s.shapes.items.filter(function (x) { return M.sel.indexOf(x.id) >= 0; }) : []; }, load: function () { var s = current(); if (s) work.push(s.read()); }, getItemAt: function (i) { return this.items[i]; } }; },
      insertSlidesFromBase64: function (b64, opt) { window.__count.inserts++; M.inserted.push({ b64: b64, opt: opt }); M.slides.splice(M.slides.map(function (s) { return s.id; }).indexOf(opt.targetSlideId) + 1, 0, slide(b64)); } },
      sync: function () { window.__count.syncs++; return Promise.all(work.splice(0)); } };
    return Promise.resolve().then(function () { return task(ctx); });
  };
})();
