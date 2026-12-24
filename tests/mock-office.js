/* A simulated PowerPoint for the test suite. Loaded in place of office.js by tests/run.js.

   Two decks:
     text     (default) two slides of text boxes, a card shape and two tables, with tags
     picture  window.__deck = "picture": one slide exported from tests/fixtures/slide.b64,
              with a rectangle, lines and pictures, for the tools that rebuild a slide.
              With window.__fixture set to the charts export, it also has the two charts.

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
window.__fixture = window.__fixture || (window.__fx && (window.__deck === "picture" ? window.__fx.slide : window.__fx.theme));
if (window.__deck === "picture") (function(){
  var shapes=[], M=window.__m={inserted:[],deleted:[],sel:[],slides:[]};
  function sh(id,type,name,l,t,w,h,extra){ var s=Object.assign({id:id,type:type,name:name,left:l,top:t,width:w,height:h,load:function(){}},extra||{}); shapes.push(s); return s; }
  sh('rect','GeometricShape','Rectangle 1',50,50,144,72);
  sh('vline','Line','Straight Connector 2',300,50,0,144);
  sh('hline','Line','Straight Connector 3',300,250,72,0);
  sh('dline','Line','Straight Connector 4',400,50,72,54);
  sh('pic','Image','Photo',100,100,200,100);
  sh('pic2','Image','Cropped photo',100,300,200,100);
  sh('ph','Placeholder','Picture Placeholder 2',500,100,150,150,{placeholderFormat:{containedType:'Image',load:function(){}}});
  if (window.__fx && window.__fixture === window.__fx.charts) { sh('chart1','Chart','Chart 1',36,108,432,324,{tags:tagsColl(M.chartTags={})}); sh('chart2','Chart','Chart 2',504,108,396,324,{tags:tagsColl({})}); }
  M.shapes=shapes; M.byId=function(id){ return shapes.filter(function(s){return s.id===id;})[0]; };
  function slide(id){ return {id:id, slideMaster:{id:'m1',load:function(){}}, shapes:{items:[],load:function(){}}, setSelectedShapes:function(ids){ M.selectedAfter=ids; }, exportAsBase64:function(){ window.__count.exports++; return {value:window.__fixture}; }, delete:function(){ window.__count.deletes++; M.deleted.push(id); M.slides=M.slides.filter(function(x){return x.id!==id;}); }}; }
  M.slides=[slide('s1'),slide('s2')];
  function coll(items){ return { items:items, load:function(){}, getItemAt:function(i){ return items[i]; } }; }
  var presTags=window.__tags||{}; M.presTags=presTags; function tagsColl(store){ return { add:function(k,v){store[k.toUpperCase()]=String(v);}, delete:function(k){delete store[k.toUpperCase()];}, getItemOrNullObject:function(k){ var K=k.toUpperCase(); return { isNullObject:!(K in store), value:store[K], load:function(){} }; } }; }
  window.PowerPoint={ run:function(task){ var ctx={ presentation:{ tags:tagsColl(presTags),
      slides:{ get items(){return M.slides;}, load:function(){}, getItem:function(id){ return M.slides.filter(function(s){return s.id===id;})[0]; } },
      getSelectedShapes:function(){ return coll(M.sel.map(M.byId)); },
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
  window.PowerPoint={ GeometricShapeType:{}, run:function(task){ var ctx={ presentation:{ tags:tagsColl(presTags),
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
  window.__m.slides.forEach(function(sl){ sl.themeColorScheme={getThemeColor:function(k){ return {value:map[k]}; }}; sl.slideMaster={id:'m1',load:function(){}}; sl.exportAsBase64=function(){ window.__count.exports++; return {value:window.__fixture}; }; });
})();

})();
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
            left: b.left, top: b.top, width: b.width, height: b.height, tagStore: store, tags: tagsOf(store), load: function () {}, delete: function () { items = items.filter(function (x) { return x !== this; }, this); } };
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
