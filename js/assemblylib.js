/* Assembly library (ST.assemblyLib): the base materials, the starter assemblies and the guided questions.
   ROCKWOOL products first, then generic materials. Thicknesses are in inches; labels can be renamed per layer.
   Batt sizes follow rockwool.com/north-america (Dec 2026). */
(function () {
  "use strict";

  var ST = window.ST;
  // ---------- The base library ----------
  // kind picks the symbol. text is the label; pre and t say how the thickness joins it.
  var LIB = [{
    id: "cb80",
    g: "ROCKWOOL",
    n: "Comfortboard 80",
    k: "board",
    t: 2.5,
    text: "ROCKWOOL Comfortboard® 80 insulation",
    tl: 1
  }, {
    id: "cb110",
    g: "ROCKWOOL",
    n: "Comfortboard 110",
    k: "board",
    t: 2,
    text: "ROCKWOOL Comfortboard® 110 insulation",
    tl: 1
  }, {
    id: "cavity",
    g: "ROCKWOOL",
    n: "CAVITYROCK",
    k: "cavity",
    t: 3.5,
    text: "ROCKWOOL CAVITYROCK® insulation",
    tl: 1
  }, {
    id: "toprock",
    g: "ROCKWOOL",
    n: "TOPROCK DD",
    k: "board",
    t: 2.5,
    text: "ROCKWOOL TOPROCK® DD insulation",
    tl: 1
  }, {
    id: "batt",
    g: "ROCKWOOL",
    n: "Comfortbatt",
    k: "batt",
    t: 5.5,
    text: "ROCKWOOL Comfortbatt®",
    pre: "Fill cavity with ",
    tl: 1
  }, {
    id: "sns",
    g: "ROCKWOOL",
    n: "Safe'n'Sound",
    k: "batt",
    t: 3,
    text: "ROCKWOOL Safe'n'Sound®",
    tl: 1
  }, {
    id: "afb",
    g: "ROCKWOOL",
    n: "AFB",
    k: "batt",
    t: 3.5,
    text: "ROCKWOOL AFB®",
    tl: 1
  }, {
    id: "jbatt",
    g: "ROCKWOOL",
    n: "Joists with Comfortbatt",
    k: "joist",
    t: 9.25,
    text: '2x10 joists @ 16" o.c., fill cavity with ROCKWOOL Comfortbatt®',
    fill: "batt",
    sp: 16
  }, {
    id: "rbatt",
    g: "ROCKWOOL",
    n: "Rafters with Comfortbatt",
    k: "joist",
    t: 9.25,
    text: "2x10 roof structure, optional ROCKWOOL Comfortbatt®",
    fill: "batt",
    sp: 24
  }, {
    id: "gyp",
    g: "Boards",
    n: "Gypsum board",
    k: "plain",
    t: 0.5,
    text: "Gypsum board c/w 2 layers latex paint"
  }, {
    id: "egyp",
    g: "Boards",
    n: "Exterior gypsum",
    k: "egyp",
    t: 0.5,
    text: "Exterior gypsum board sheathing"
  }, {
    id: "xsheath",
    g: "Boards",
    n: "Exterior sheathing",
    k: "dots",
    t: 0.5,
    text: "Exterior sheathing"
  }, {
    id: "ncdeck",
    g: "Roofing",
    n: "Non-combustible deck",
    k: "dots",
    t: 0.625,
    text: "Non-combustible roof deck"
  }, {
    id: "ply",
    g: "Boards",
    n: "Plywood or OSB",
    k: "ply",
    t: 0.5,
    text: "Plywood/OSB sheathing"
  }, {
    id: "zip",
    g: "Boards",
    n: "Sheathing with membrane",
    k: "ply",
    t: 0.5,
    text: "Sheathing with integrated membrane (AB/WRB), joints taped"
  }, {
    id: "subfl",
    g: "Boards",
    n: "Plywood subfloor",
    k: "ply",
    t: 0.75,
    text: "Plywood/OSB subfloor"
  }, {
    id: "joist",
    g: "Framing",
    n: "Joists, empty",
    k: "joist",
    t: 9.25,
    text: '2x10 floor joists @ 16" o.c.',
    sp: 16
  }, {
    id: "rc",
    g: "Framing",
    n: "Resilient channel",
    k: "rc",
    t: 0.5,
    text: 'Resilient channel @ 24" o.c.',
    sp: 24
  }, {
    id: "wrb",
    g: "Membranes",
    n: "Sheathing membrane",
    k: "wrb",
    t: 0,
    text: "Vapor permeable sheathing membrane (AB/WRB)"
  }, {
    id: "abi",
    g: "Membranes",
    n: "Air barrier, impermeable",
    k: "abi",
    t: 0,
    text: "Air barrier membrane (vapor impermeable)"
  }, {
    id: "vcl",
    g: "Membranes",
    n: "Vapour control",
    k: "vcl",
    t: 0,
    text: "Vapor control layer"
  }, {
    id: "bpaper",
    g: "Membranes",
    n: "Building paper",
    k: "wrb",
    t: 0,
    text: "Building paper (bond break)"
  }, {
    id: "poly",
    g: "Membranes",
    n: "Polyethylene",
    k: "vcl",
    t: 0,
    text: "Polyethylene sheet, all laps and edges sealed"
  }, {
    id: "under",
    g: "Membranes",
    n: "Underlayment",
    k: "under",
    t: 0,
    text: "Roof underlayment (vapor impermeable)"
  }, {
    id: "gap",
    g: "Cladding",
    n: "Drainage gap",
    k: "gap",
    t: 1,
    text: "drainage gap",
    pre: "Min. ",
    tl: 1
  }, {
    id: "strap",
    g: "Cladding",
    n: "Strapping",
    k: "gap",
    t: 0.75,
    text: "vertical strapping and air space",
    tl: 1
  }, {
    id: "lap",
    g: "Cladding",
    n: "Lap siding",
    k: "lap",
    t: 0.6,
    text: "Lightweight horizontal cladding (fiber-cement, wood, vinyl siding)"
  }, {
    id: "brick",
    g: "Cladding",
    n: "Brick",
    k: "brick",
    t: 3.625,
    text: "Heavy cladding (brick, stone, etc.)"
  }, {
    id: "stucco",
    g: "Cladding",
    n: "Stucco",
    k: "stucco",
    t: 0.875,
    text: "Stucco cladding over self-furring lath"
  }, {
    id: "cmp",
    g: "Cladding",
    n: "Composite metal panel",
    k: "cmp",
    t: 0.135,
    text: "Composite metal panel cladding system"
  }, {
    id: "steel",
    g: "Cladding",
    n: "Steel panel",
    k: "profile",
    t: 0.875,
    text: "Steel profiled exterior cladding"
  }, {
    id: "metal",
    g: "Roofing",
    n: "Metal roof panel",
    k: "rpanel",
    t: 1.07,
    text: "Roof covering (e.g. metal roof panel)"
  }, {
    id: "shingle",
    g: "Roofing",
    n: "Asphalt shingles",
    k: "shingle",
    t: 0.375,
    text: "Roof covering (asphalt shingles)"
  }, {
    id: "foam",
    g: "Other",
    n: "Spray foam",
    k: "foam",
    t: 2,
    text: "Closed cell spray foam insulation",
    tl: 1
  }, {
    id: "slab",
    g: "Other",
    n: "Concrete",
    k: "conc",
    t: 4,
    text: "Concrete slab on grade"
  }, {
    id: "gravel",
    g: "Other",
    n: "Gravel",
    k: "gravel",
    t: 6,
    text: "Free-draining gravel"
  }];
  var M = Object.fromEntries(LIB.map(function (m) {
    return [m.id, m];
  }));
  var Ly = function (id, o) {
    return Object.assign({
      m: id,
      t: M[id].t,
      text: M[id].text
    }, o || {});
  };
  // Starter cavities name their framing, as the guided ones do
  var wood = function (size, t) {
    return { t: t, frame: size + ' wood studs @ 16" o.c.', fx: { mat: "wood", ft: "std", sp: 16, d: t } };
  };
  var steel = function () {
    return { t: 6, frame: '6" steel stud framed wall @ 16" o.c.', fx: { mat: "steel", ft: "std", sp: 16, d: 6 } };
  };
  var TYPEX = '2 layers of ⅝" (16mm) Type X gypsum board';
  var STARTS = {
    wall: [{
      n: "Wood frame, light cladding",
      L: function () {
        return [Ly("lap"), Ly("strap"), Ly("cb80"), Ly("wrb"), Ly("ply"), Ly("batt", wood("2x6", 5.5)), Ly("poly", {
          text: "Polyethylene sheet"
        }), Ly("gyp")];
      }
    }, {
      n: "Wood frame, brick",
      L: function () {
        return [Ly("brick"), Ly("gap"), Ly("cb80"), Ly("wrb"), Ly("ply"), Ly("batt", wood("2x6", 5.5)), Ly("vcl"), Ly("gyp")];
      }
    }, {
      n: "Steel frame, brick",
      L: function () {
        return [Ly("brick"), Ly("gap"), Ly("cavity"), Ly("wrb", {
          text: "Self-adhered vapor permeable membrane (AB/WRB)"
        }), Ly("egyp"), Ly("batt", steel()), Ly("vcl"), Ly("gyp", {
          t: 0.625
        })];
      }
    }, {
      n: "Steel frame, steel panel",
      L: function () {
        return [Ly("steel"), Ly("gap", {
          t: 1.5,
          text: "intermittent cladding attachment and air space",
          pre: ""
        }), Ly("cb80", {
          t: 3
        }), Ly("wrb"), Ly("egyp"), Ly("batt", steel()), Ly("vcl"), Ly("gyp", {
          t: 0.625,
          text: "Interior finishes"
        })];
      }
    }, {
      n: "Stucco",
      L: function () {
        return [Ly("stucco"), Ly("bpaper"), Ly("cb110", {
          t: 1.5,
          text: "ROCKWOOL Comfortboard® 80/110"
        }), Ly("wrb"), Ly("ply", {
          text: "Exterior sheathing"
        }), Ly("batt", Object.assign(wood("2x4", 3.5), {
          pre: "",
          text: "ROCKWOOL Comfortbatt®"
        })), Ly("vcl"), Ly("gyp", {
          text: "Interior finishes"
        })];
      }
    }, {
      n: "Interior wood wall",
      int: true,
      L: function () {
        return build(settle({ kind: "int" }));
      }
    }, {
      n: "Interior steel wall",
      int: true,
      L: function () {
        return build(settle({ kind: "int", mat: "steel" }));
      }
    }],
    floor: [{
      n: "Slab on grade",
      L: function () {
        return [Ly("slab"), Ly("poly"), Ly("cb80"), Ly("gravel")];
      }
    }, {
      n: "Exposed floor",
      L: function () {
        return [Ly("subfl"), Ly("vcl"), Ly("jbatt"), Ly("cb80"), Ly("strap", {
          text: "strapping"
        }), Ly("gyp", {
          text: "Soffit finish"
        })];
      }
    }, {
      n: "Floor between units",
      L: function () {
        return [Ly("subfl"), Ly("joist", {
          text: "2x10 floor joists @ 16\" o.c., ROCKWOOL Safe'n'Sound® between",
          fill: "sns"
        }), Ly("rc"), Ly("gyp", {
          t: 0.625,
          text: TYPEX
        }), Ly("gyp", {
          t: 0.625,
          text: ""
        })];
      }
    }],
    roof: [{
      n: "Shingles, combustible deck",
      L: function () {
        return [Ly("shingle"), Ly("under"), Ly("ply", {
          t: 0.625,
          text: "Combustible roof deck"
        }), Ly("cb80"), Ly("wrb", {
          text: "Air barrier membrane (vapor permeable)"
        }), Ly("ply", {
          t: 0.625,
          text: "Roof deck sheathing"
        }), Ly("rbatt"), Ly("gyp", {
          text: "Optional interior finishes"
        })];
      }
    }, {
      n: "Metal roof",
      L: function () {
        return [Ly("metal"), Ly("under"), Ly("ply", {
          t: 0.625,
          text: "Combustible roof deck"
        }), Ly("toprock"), Ly("toprock", {
          t: 2
        }), Ly("wrb", {
          text: "Air barrier membrane (vapor permeable)"
        }), Ly("ply", {
          t: 0.625,
          text: "Roof deck sheathing"
        }), Ly("rbatt"), Ly("gyp", {
          text: "Optional interior finishes"
        })];
      }
    }]
  };
  // ---------- Guided mode: questions in building order, each answer rebuilds the layers ----------
  // Framing sizes are actual depths in inches. Advanced framing is 2x6 at 24" o.c.; staggered stud is 2x4 studs
  // staggered on 2x6 plates; a double stud wall is two rows of 2x4 studs with a gap between them.
  var WOOD = {
    "2x4": 3.5,
    "2x6": 5.5,
    "2x8": 7.25,
    "2x10": 9.25,
    "2x12": 11.25
  };
  var STEEL = {
    '2½"': 2.5,
    '3⅝"': 3.625,
    '6"': 6,
    '8"': 8
  };
  var IJOIST = {
    '9½"': 9.5,
    '11⅞"': 11.875,
    '14"': 14,
    '16"': 16
  };
  // Batt thicknesses sold in North America (rockwool.com/north-america sizes tables, Dec 2026), by framing
  var SIZES = {
    sns: {
      wood: [3, 6],
      steel: [3, 6],
      ijoist: [3, 6]
    },
    afb: {
      steel: [1, 1.5, 2, 2.5, 3, 3.5, 4, 5, 6],
      wood: [3, 3.5]
    },
    batt: {
      wood: [3.5, 5.5, 7.25, 8, 9.5],
      steel: [3.5, 6, 7.25, 8]
    }
  };
  var BATT = {
    sns: "ROCKWOOL Safe'n'Sound®",
    afb: "ROCKWOOL AFB®",
    batt: "ROCKWOOL Comfortbatt®",
    optbatt: "ROCKWOOL Comfortbatt®"
  };
  var opt = function (v, n, d, m) {
    return {
      v: v,
      n: n,
      d: d,
      m: m
    };
  };
  var isWall = function (A) {
    return A.kind === "ext" || A.kind === "int";
  };
  var units = function (A) {
    return A.kind === "floor" && A.floor === "units";
  };
  var framed = function (A) {
    return !(A.kind === "floor" && A.floor === "slab");
  };
  // Assemblies with layers outside the framing that take continuous insulation and vapor control
  var outside = function (A) {
    return A.kind === "ext" || A.kind === "roof" || A.kind === "floor" && A.floor !== "units";
  };
  var QS = [{
    k: "kind",
    q: "What are you drawing?",
    o: function () {
      return [opt("ext", "Exterior wall", "Cladding to interior finish"), opt("int", "Interior wall", "Partition between rooms or units"), opt("floor", "Floor", "Over unheated space, between units, or slab"), opt("roof", "Roof", "Sloped roof with insulation above the deck")];
    },
    d: function () {
      return "ext";
    }
  }, {
    k: "floor",
    q: "What kind of floor?",
    when: function (A) {
      return A.kind === "floor";
    },
    o: function () {
      return [opt("exposed", "Over unheated space", "Cantilever, garage or porch below"), opt("units", "Between units", "Sound separation between floors"), opt("slab", "Slab on grade", "Concrete slab on insulation")];
    },
    d: function () {
      return "exposed";
    }
  }, {
    k: "cover",
    q: "What covers the roof?",
    when: function (A) {
      return A.kind === "roof";
    },
    o: function () {
      return [opt("shingle", "Asphalt shingles", "", "shingle"), opt("metal", "Metal roof panel", "With a ventilated air gap", "metal")];
    },
    d: function () {
      return "shingle";
    }
  }, {
    k: "deck",
    q: "What is the roof deck?",
    when: function (A) {
      return A.kind === "roof";
    },
    o: function () {
      return [opt("ply", "Combustible deck", "Plywood or OSB", "ply"), opt("ncdeck", "Non-combustible deck", "", "ncdeck")];
    },
    d: function () {
      return "ply";
    }
  }, {
    k: "mat",
    q: "Wood or steel framing?",
    when: function (A) {
      return isWall(A);
    },
    o: function () {
      return [opt("wood", "Wood"), opt("steel", "Steel")];
    },
    d: function () {
      return "wood";
    }
  }, {
    k: "ftype",
    q: "Which framing type?",
    when: function (A) {
      return isWall(A) && A.mat === "wood";
    },
    o: function (A) {
      return [opt("std", "Standard", 'Studs at 16" o.c.'), opt("adv", "Advanced framing", '2x6 at 24" o.c., fewer studs'), opt("stag", "Staggered stud", "2x4 studs staggered on 2x6 plates"), opt("dbl", "Double stud", "Two rows of 2x4 studs")];
    },
    d: function () {
      return "std";
    }
  }, {
    k: "jtype",
    q: function (A) {
      return A.kind === "roof" ? "Which rafters?" : "Which joists?";
    },
    when: function (A) {
      return A.kind === "floor" && A.floor !== "slab" || A.kind === "roof";
    },
    o: function (A) {
      return [opt("sawn", A.kind === "roof" ? "Sawn rafters" : "Sawn joists", "Dimension lumber"), opt("ijoist", "I-joists", "Engineered wood")];
    },
    d: function () {
      return "sawn";
    }
  }, {
    k: "size",
    q: function (A) {
      return isWall(A) ? "Stud size?" : A.kind === "roof" ? "Rafter depth?" : "Joist depth?";
    },
    when: function (A) {
      return framed(A) && !(isWall(A) && A.mat === "wood" && (A.ftype === "adv" || A.ftype === "stag"));
    },
    o: function (A) {
      if (isWall(A) && A.mat === "steel") return Object.keys(STEEL).filter(function (k) {
        return A.kind === "int" || k !== '2½"';
      }).map(function (k) {
        return opt(k, k + " steel studs");
      });
      if (isWall(A) && A.ftype === "dbl") return [opt("9.5", '9½" overall', '2x4 rows with a 2½" gap'), opt("11.5", '11½" overall', '2x4 rows with a 4½" gap'), opt("12", '12" overall', '2x4 rows with a 5" gap')];
      if (isWall(A)) return ["2x4", "2x6"].map(function (k) {
        return opt(k, k + " studs");
      });
      if (A.jtype === "ijoist") return Object.keys(IJOIST).map(function (k) {
        return opt(k, k + " I-joists");
      });
      return ["2x8", "2x10", "2x12"].map(function (k) {
        return opt(k, k + (A.kind === "roof" ? " rafters" : " joists"));
      });
    },
    d: function (A) {
      return isWall(A) ? A.mat === "steel" ? A.kind === "int" ? '3⅝"' : '6"' : A.ftype === "dbl" ? "9.5" : A.kind === "int" ? "2x4" : "2x6" : A.jtype === "ijoist" ? '11⅞"' : "2x10";
    }
  }, {
    k: "oc",
    q: "On center spacing?",
    when: function (A) {
      return framed(A) && !(isWall(A) && A.mat === "wood" && A.ftype === "adv");
    },
    o: function (A) {
      return (isWall(A) ? ["12", "16", "24"] : ["12", "16", "19.2", "24"]).map(function (k) {
        return opt(k, k + '" o.c.');
      });
    },
    d: function (A) {
      return A.kind === "roof" ? "24" : "16";
    }
  }, {
    k: "cav",
    q: function (A) {
      return A.kind === "roof" ? "Insulation between the rafters?" : "Insulation in the cavity?";
    },
    when: function (A) {
      return framed(A);
    },
    o: function (A) {
      return cavOpts(A).filter(function (v) {
        return v === "none" || fits(A, v).length;
      }).map(function (v) {
        return {
          batt: opt("batt", "ROCKWOOL Comfortbatt®", "Thermal batt", "batt"),
          optbatt: opt("optbatt", "Optional Comfortbatt®", "Drawn dashed", "batt"),
          sns: opt("sns", "ROCKWOOL Safe'n'Sound®", "Fire and sound batt", "sns"),
          afb: opt("afb", "ROCKWOOL AFB®", "Fire and sound batt for steel studs", "afb"),
          none: opt("none", "None")
        }[v];
      });
    },
    d: function (A) {
      return cavOpts(A)[0];
    }
  }, {
    k: "cavt",
    q: "Batt thickness?",
    when: function (A) {
      return framed(A) && A.cav && A.cav !== "none" && A.cav !== "optbatt";
    },
    o: function (A) {
      return fits(A, A.cav).map(function (t) {
        return opt(String(t), ST.assembly.inch(t), cavityDepth(A) - t > 0.4 ? "Leaves an air space" : "Fills the cavity");
      });
    },
    d: function (A) {
      var f = fits(A, A.cav);
      return String(A.cav === "sns" && f.includes(A.kind === "floor" ? 6 : 3) ? A.kind === "floor" ? 6 : 3 : f[f.length - 1]);
    }
  }, {
    k: "clad",
    q: "What cladding?",
    when: function (A) {
      return A.kind === "ext";
    },
    o: function () {
      return [opt("lap", "Lap siding", "Over strapping", "lap"), opt("brick", "Brick", "With a drainage gap", "brick"), opt("stucco", "Stucco", "Over self-furring lath", "stucco"), opt("steel", "Steel panel", "Profiled, on girts", "steel"), opt("cmp", "Composite metal panel", "On hat tracks", "cmp")];
    },
    d: function () {
      return "lap";
    }
  }, {
    k: "ci",
    q: function (A) {
      return A.kind === "roof" ? "Insulation above the deck?" : A.kind === "floor" ? "Insulation under the joists or slab?" : "Continuous insulation outside the sheathing?";
    },
    when: outside,
    o: function (A) {
      return [opt("cb80", "ROCKWOOL Comfortboard® 80", "", "cb80"), opt("cb110", "ROCKWOOL Comfortboard® 110", "", "cb110")].concat(A.kind === "ext" ? [opt("cavity", "ROCKWOOL CAVITYROCK®", "Behind brick and masonry", "cavity")] : []).concat(A.kind === "roof" ? [opt("toprock", "ROCKWOOL TOPROCK® DD", "", "toprock")] : []).concat(A.kind === "floor" && A.floor === "slab" ? [] : [opt("none", "None")]);
    },
    d: function (A) {
      return A.kind === "ext" && A.clad === "brick" ? "cavity" : A.kind === "floor" && A.floor === "slab" ? "cb110" : "cb80";
    }
  }, {
    k: "cit",
    q: "How thick?",
    when: function (A) {
      return A.ci && A.ci !== "none" && outside(A);
    },
    o: function (A) {
      return (A.kind === "roof" ? ["2.5", "5", "7.5"] : A.ci === "cavity" ? ["2", "2.5", "3", "3.5", "4"] : ["1.25", "1.5", "2", "2.5", "3", "4"]).map(function (k) {
        return opt(k, A.kind === "roof" ? k === "2.5" ? '1 layer, 2½"' : k === "5" ? '2 layers of 2½"' : '3 layers of 2½"' : ST.assembly.inch(+k));
      });
    },
    d: function (A) {
      return A.kind === "roof" ? "5" : A.ci === "cavity" ? "3.5" : "2.5";
    }
  }, {
    k: "sheath",
    q: "Sheathing on the framing?",
    when: function (A) {
      return A.kind === "ext";
    },
    o: function () {
      return [opt("ply", "Plywood or OSB", "", "ply"), opt("egyp", "Exterior gypsum", "", "egyp"), opt("none", "None")];
    },
    d: function (A) {
      return A.mat === "steel" ? "egyp" : "ply";
    }
  }, {
    k: "ab",
    q: function (A) {
      return A.kind === "roof" ? "Air barrier on the roof deck sheathing?" : "Air barrier and water resistive barrier?";
    },
    when: function (A) {
      return A.kind === "ext" || A.kind === "roof" && A.ci !== "none";
    },
    o: function (A) {
      return [opt("wrb", "Yes, vapor permeable", A.kind === "ext" ? "Sheathing membrane (AB/WRB)" : "", "wrb"), opt("abi", "Yes, vapor impermeable", "", "abi")].concat(A.kind !== "ext" ? [opt("none", "No")] : A.sheath === "ply" ? [opt("zip", "Built into the sheathing", "Panels with taped joints", "zip")] : []);
    },
    d: function () {
      return "wrb";
    }
  }, {
    k: "vb",
    q: "Vapor control on the warm side?",
    when: outside,
    o: function (A) {
      return [opt("vcl", "Vapor control layer", "", "vcl"), opt("poly", "Polyethylene sheet", "", "poly"), opt("none", "None")];
    },
    d: function (A) {
      return A.kind === "floor" && A.floor === "slab" ? "poly" : A.kind === "roof" && A.cav !== "batt" ? "none" : "vcl";
    }
  }, {
    k: "rc",
    q: "Resilient channel under the joists?",
    when: units,
    o: function () {
      return [opt("rc", "Resilient channel", "Ceiling board hung on the channel", "rc"), opt("none", "None")];
    },
    d: function () {
      return "rc";
    }
  }, {
    k: "fin",
    q: function (A) {
      return A.kind === "int" ? "Finish on both sides?" : A.kind === "floor" && A.floor === "exposed" ? "Finish below?" : "Interior finish?";
    },
    when: framed,
    o: function (A) {
      return [opt("0.5", '½" gypsum board', "", "gyp"), opt("0.625", '⅝" gypsum board', "", "gyp")].concat(A.kind === "int" || A.kind === "floor" && A.floor === "units" ? [opt("2x0.625", units(A) ? '2 layers of ⅝" Type X gypsum' : '2 layers of ⅝" gypsum', "", "gyp")] : []).concat(A.kind === "roof" ? [opt("opt", "Optional interior finishes", "Drawn dashed", "gyp")] : []).concat([opt("none", "None")]);
    },
    d: function (A) {
      return A.kind === "roof" ? "opt" : units(A) ? "2x0.625" : A.kind === "int" ? "0.625" : "0.5";
    }
  }];
  var active = function (A) {
    return QS.filter(function (q) {
      return !q.when || q.when(A);
    });
  };
  // Fill in defaults for every question that applies, in order, keeping answers already given
  function settle(A) {
    var B = Object.assign({}, A);
    for (var _i2 = 0; _i2 < QS.length; _i2++) {
      var q = QS[_i2];
      if (q.when && !q.when(B)) continue;
      var vs = q.o(B).map(function (o) {
        return o.v;
      });
      if (!vs.includes(B[q.k])) B[q.k] = q.d(B);
    }
    return B;
  }
  var oc = function (A) {
    return A.ftype === "adv" && A.mat === "wood" ? "24" : A.oc;
  };
  // Cavity products in the order offered, first is the default: interior wood walls take Safe'n'Sound,
  // steel partitions take AFB, floors between units take 6" Safe'n'Sound, exterior walls and roofs take Comfortbatt
  function cavOpts(A) {
    if (A.kind === "int") return A.mat === "steel" ? ["afb", "sns", "none"] : ["sns", "afb", "none"];
    if (A.kind === "floor") return A.floor === "units" ? ["sns", "batt", "none"] : ["batt", "sns", "none"];
    if (A.kind === "roof") return vent(A) ? ["batt", "none"] : ["optbatt", "batt", "none"];
    return ["batt", "none"];
  }
  // A roof with nothing above the deck is vented: the rafters keep a ventilated air space under the deck
  var VENT = 2.5;
  var vent = function (A) {
    return A.kind === "roof" && A.ci === "none";
  };
  var frameMat = function (A) {
    return isWall(A) ? A.mat : A.jtype === "ijoist" ? "ijoist" : "wood";
  };
  // Thicknesses of a product that fit the framing depth (Comfortbatt has no I-joist sizes, so it uses the wood ones)
  function fits(A, p) {
    if (p === "none" || p === "optbatt") return [1];
    var t = SIZES[p],
      D = cavityDepth(A) - (vent(A) ? VENT : 0);
    if (!t || !D) return [];
    var list = t[frameMat(A)] || t.wood || [];
    return list.filter(function (x) {
      return x <= D + (p === "batt" ? 0.26 : 0.01);
    }); // a 9½" Comfortbatt fits a 2x10 (9¼") cavity
  }
  function cavityDepth(A) {
    if (isWall(A)) {
      if (A.mat === "steel") return STEEL[A.size];
      if (A.ftype === "adv" || A.ftype === "stag") return 5.5;
      if (A.ftype === "dbl") return +A.size;
      return WOOD[A.size];
    }
    return A.jtype === "ijoist" ? IJOIST[A.size] : WOOD[A.size];
  }
  function frameText(A) {
    var s = " @ " + oc(A) + '" o.c.'; // kept on one line when labels wrap
    if (isWall(A)) {
      if (A.mat === "steel") return A.size + " steel stud framed wall" + s;
      if (A.ftype === "adv") return '2x6 wood studs @ 24" o.c. (advanced framing)';
      if (A.ftype === "stag") return "2x4 wood studs staggered" + s + " on 2x6 plates";
      if (A.ftype === "dbl") return "Double 2x4 wood stud wall, " + ST.assembly.inch(+A.size) + " overall, studs" + s;
      return A.size + " wood studs" + s;
    }
    var what = A.kind === "roof" ? "rafters" : "floor joists";
    return A.jtype === "ijoist" ? A.size + " I-joist " + what + s : A.size + " " + what + s;
  }
  // The cavity: insulation (or air) at the framing depth, with the framing named on it
  function cavity(A) {
    var D = cavityDepth(A),
      fr = frameText(A),
      out = [];
    var fx = {
      mat: frameMat(A),
      ft: isWall(A) ? A.ftype || "std" : "std",
      sp: +oc(A),
      d: D
    };
    if (A.cav === "none") return [Ly("gap", {
      t: D,
      text: "",
      frame: fr,
      fx: fx
    })];
    if (A.cav === "optbatt") return [Ly("batt", {
      t: D,
      frame: fr,
      fx: fx,
      text: "Optional ROCKWOOL Comfortbatt®",
      pre: "",
      tl: 0
    })];
    var V = vent(A) ? VENT : 0,
      t = Math.min(D - V, +A.cavt || D),
      m = A.cav === "batt" ? "batt" : A.cav;
    out.push(Ly(m, Object.assign({
      t: t,
      frame: fr,
      fx: fx,
      text: BATT[A.cav]
    }, +A.cavt > D + 0.01 ? {
      lt: +A.cavt
    } : {}, D - t > 0.4 ? {
      pre: ""
    } : {})));
    // A vented roof keeps its air space under the deck, above the batt
    if (V) {
      out.unshift(Ly("gap", {
        t: D - t,
        lt: V,
        text: "ventilated air space with baffles",
        pre: "Min. ",
        ca: 1
      }));
      return out;
    }
    // A part fill leaves an air space. In a floor the batt sits flush with the bottom of the joists, so the air is above it
    if (D - t > 0.4) {
      var g = Ly("gap", {
        t: D - t,
        text: ""
      });
      if (A.kind === "floor") out.unshift(g);else out.push(g);
    }
    return bothRows(out);
  }
  // Staggered studs leave a cavity on each side of the wall: the insulation goes in both. The rest of the depth beside
  // a part fill takes the same product (one callout) rather than air, and goes back to air when the studs stop being
  // staggered
  function bothRows(layers) {
    var plain = function (x) { return x && !x.fx && x.frame === undefined && !String(x.text || "").trim(); };
    layers.forEach(function (l, i) {
      var n = layers[i + 1];
      if (!l.fx || !plain(n)) return;
      var stag = l.fx.ft === "stag" && M[l.m].k === "batt", row = " in each stud row";
      if (stag && n.m === "gap") {
        // Drawn to fill the second row, labelled as the same product in each row
        layers[i + 1] = Ly(l.m, { t: n.t, text: "", pre: "" });
        if (l.text.indexOf(row) < 0) l.text += row;
      } else if (!stag && n.m === l.m && M[l.m].k === "batt") {
        layers[i + 1] = Ly("gap", { t: n.t, text: "" });
        l.text = l.text.replace(row, "");
      }
    });
    return layers;
  }
  var finish = function (A, side) {
    if (A.fin === "none") return [];
    if (A.fin === "opt") return [Ly("gyp", {
      text: "Optional interior finishes"
    })];
    // Two layers are drawn as two boards, with one callout on the first
    if (A.fin === "2x0.625") return [Ly("gyp", {
      t: 0.625,
      text: units(A) ? TYPEX : '2 layers of ⅝" (16mm) gypsum board'
    }), Ly("gyp", {
      t: 0.625,
      text: ""
    })];
    return [Ly("gyp", {
      t: +A.fin,
      text: A.kind === "floor" && A.floor === "exposed" ? "Soffit finish" : "Gypsum board"
    })];
  };
  var vbar = function (A) {
    return A.vb === "none" ? [] : [Ly(A.vb, A.vb === "poly" ? {
      text: "Polyethylene sheet, all laps and edges sealed"
    } : {})];
  };
  function build(A) {
    var L = [];
    if (A.kind === "ext") {
      var clad = {
        lap: [Ly("lap"), Ly("strap")],
        brick: [Ly("brick"), Ly("gap")],
        stucco: [Ly("stucco"), Ly("bpaper")],
        steel: [Ly("steel"), Ly("gap", {
          t: 1,
          text: "intermittent cladding attachment and air space",
          pre: ""
        })],
        cmp: [Ly("cmp"), Ly("gap", {
          t: 1.5,
          text: "air space",
          pre: ""
        })]
      }[A.clad];
      L.push.apply(L, clad);
      if (A.ci !== "none") L.push(Ly(A.ci, {
        t: +A.cit
      }));
      if (A.ab === "zip") L.push(Ly("zip"));
      else if (A.ab !== "none") L.push(Ly(A.ab, A.ab === "abi" ? {
        text: "Air barrier membrane (vapor impermeable)"
      } : {}));
      if (A.sheath !== "none" && A.ab !== "zip") L.push(Ly(A.sheath, {
        t: 0.5
      }));
      L.push.apply(L, cavity(A).concat(vbar(A), finish(A)));
    } else if (A.kind === "int") {
      var f = finish(A);
      L.push.apply(L, f.map(function (x) {
        return Object.assign({}, x);
      }).concat(cavity(A), f.map(function (x) {
        return Object.assign({}, x, {
          text: ""
        });
      })));
    } else if (A.kind === "roof") {
      L.push(A.cover === "metal" ? Ly("metal", {
        text: "Roof covering (metal roof panel) with ventilated air gap"
      }) : Ly("shingle"));
      L.push(Ly("under"), A.deck === "ply" ? Ly("ply", {
        t: 0.625,
        text: "Combustible roof deck"
      }) : Ly("ncdeck"));
      if (A.ci !== "none") {
        // Each layer is drawn at its own share of the chosen total, so 5" in 2 layers draws and labels 2½" each
        var n = Math.max(1, Math.round(+A.cit / 2.5));
        for (var i = 0; i < n; i++) L.push(Ly(A.ci, i ? {
          t: +A.cit / n,
          text: ""
        } : {
          t: +A.cit / n,
          text: M[A.ci].text + (n > 1 ? ", " + n + " layers, joints offset and staggered" : "")
        }));
      }
      if (A.ci !== "none" && A.ab !== "none") L.push(Ly(A.ab, {
        text: A.ab === "abi" ? "Air barrier membrane (vapor impermeable)" : "Air barrier membrane (vapor permeable)"
      }));
      if (A.ci !== "none") L.push(Ly("ply", {
        t: 0.625,
        text: "Roof deck sheathing"
      }));
      L.push.apply(L, cavity(A).concat(vbar(A), finish(A)));
    } else if (A.floor === "slab") {
      L.push.apply(L, [Ly("slab")].concat(vbar(A), [Ly(A.ci, {
        t: +A.cit
      }), Ly("gravel")]));
    } else {
      L.push.apply(L, [Ly("subfl")].concat(A.floor === "exposed" ? vbar(A) : [], cavity(A)));
      if (units(A) && A.rc === "rc") L.push(Ly("rc"));
      if (A.floor === "exposed") {
        if (A.ci !== "none") L.push(Ly(A.ci, {
          t: +A.cit
        }));
        L.push(Ly("strap", {
          text: "strapping"
        }));
      }
      L.push.apply(L, finish(A));
    }
    return L;
  }
  // ---------- Framing picks in the editor ----------
  // The editor offers the guided framing questions on the cavity row, so studs, joists and rafters can be picked by
  // material, type, size and spacing. l.fa keeps the answers; fx, frame and the depth follow from them.
  var FRAME_KEYS = ["mat", "ftype", "jtype", "size", "oc"];
  var kindOf = function (type, interior) {
    return type === "wall" ? interior ? "int" : "ext" : type;
  };
  // The answers a framed layer stands for, read back from its framing and label when it has none of its own
  function frameAnswers(l, type, interior) {
    var A = { kind: kindOf(type, interior), floor: "units" }, fx = l.fx || {};
    if (l.fa) return settle(Object.assign(A, l.fa));
    var m = String(l.frame || "").match(/2x\d+|\d[\d½⅝⅞]*"/);
    A.mat = fx.mat === "steel" || /steel/i.test(l.frame || "") ? "steel" : "wood";
    A.jtype = fx.mat === "ijoist" || /i-?joist/i.test(l.frame || "") ? "ijoist" : "sawn";
    A.ftype = fx.ft || (/stagger/i.test(l.frame || "") ? "stag" : /double/i.test(l.frame || "") ? "dbl" : "std");
    A.oc = String(fx.sp || ((l.frame || "").match(/@\s*([\d.]+)/) || [])[1] || 16);
    if (m) A.size = m[0];
    return settle(A);
  }
  // The framing questions that apply, each with its options and the current answer
  function framePicks(A) {
    return QS.filter(function (q) {
      return FRAME_KEYS.indexOf(q.k) >= 0 && (!q.when || q.when(A));
    }).map(function (q) {
      return { k: q.k, q: typeof q.q === "function" ? q.q(A) : q.q, o: q.o(A), v: A[q.k] };
    });
  }
  // Answer k with v for the framed layer at i: later answers go back to their defaults, the label and framing follow,
  // and the cavity takes the new depth (a part fill keeps its insulation and resizes the air space beside it)
  function setFrame(layers, i, type, interior, k, v) {
    var l = layers[i], A = frameAnswers(l, type, interior), was = l.fx && l.fx.d || cavityDepth(A);
    A[k] = v;
    FRAME_KEYS.slice(FRAME_KEYS.indexOf(k) + 1).forEach(function (x) { delete A[x]; });
    A = settle(A);
    var D = cavityDepth(A), fa = {};
    FRAME_KEYS.forEach(function (x) { if (A[x] !== undefined) fa[x] = A[x]; });
    l.fa = fa;
    l.fx = { mat: frameMat(A), ft: isWall(A) ? A.ftype || "std" : "std", sp: +oc(A), d: D };
    l.frame = frameText(A);
    var air = [layers[i + 1], layers[i - 1]].filter(function (x) {
      return x && (x.m === "gap" || x.m === l.m) && !x.fx && x.frame === undefined && !String(x.text || "").trim();
    })[0];
    if (l.m !== "gap" && l.t < was - 0.01) {
      l.t = Math.min(l.t, D);
      if (air) air.t = D - l.t;
      if (air && air.t < 0.01) layers.splice(layers.indexOf(air), 1);
      else if (!air && D - l.t > 0.4) layers.splice(i + 1, 0, Ly("gap", { t: D - l.t, text: "" }));
    } else l.t = D;
    return bothRows(layers);
  }
  // Insulation id put between the studs or joists of the framed layer at i. It keeps the framing, takes the largest
  // product size that fits the cavity (Comfortbatt fills it), and leaves the rest as an air space: above the batt in a
  // floor, after it in a wall or roof. Returns the index of the insulation.
  function fillCavity(layers, i, id, type) {
    var l = layers[i], fx = l.fx || {}, D = fx.d || l.t, sz = (SIZES[id] || {})[fx.mat === "steel" ? "steel" : fx.mat === "ijoist" ? "ijoist" : "wood"] || [];
    var fit = sz.filter(function (x) { return x <= D + 0.01; }), t = id === "batt" ? D : fit.length ? fit[fit.length - 1] : Math.min(M[id].t, D);
    var o = { t: t, frame: l.frame, fx: l.fx };
    if (l.fa) o.fa = l.fa;
    if (D - t > 0.4) o.pre = "";
    var n = Ly(id, o);
    layers[i] = n;
    var air = [layers[i + 1], layers[i - 1]].filter(function (x) {
      return x && (x.m === "gap" || M[x.m].k === "batt") && !x.fx && x.frame === undefined && !String(x.text || "").trim();
    })[0];
    if (air) layers.splice(layers.indexOf(air), 1);
    i = layers.indexOf(n);
    if (D - t > 0.4) {
      var g = Ly("gap", { t: D - t, text: "" });
      if (type === "floor") { layers.splice(i, 0, g); i++; } else layers.splice(i + 1, 0, g);
    }
    bothRows(layers);
    return i;
  }
  // A new assembly: the framing alone, empty, ready for layers from the shelf
  function blank(type, interior) {
    return cavity(settle({ kind: kindOf(type, interior), floor: "units", cav: "none" }));
  }
  var typeOf = function (A) {
    return A.kind === "floor" ? "floor" : A.kind === "roof" ? "roof" : "wall";
  };
  ST.assemblyLib = {
    LIB: LIB,
    M: M,
    Ly: Ly,
    STARTS: STARTS,
    QS: QS,
    active: active,
    settle: settle,
    build: build,
    typeOf: typeOf,
    frameAnswers: frameAnswers,
    framePicks: framePicks,
    setFrame: setFrame,
    blank: blank,
    fillCavity: fillCavity,
    SIZES: SIZES
  };
})();
