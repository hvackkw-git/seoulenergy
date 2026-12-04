/* gbXML 읽기: 건물 형상(3D 표시용 다각형)과 면적 지표를 구한다.
 * 파일은 브라우저 안에서만 읽고 어디로도 보내지 않는다.
 * window.SEGbxml.parse(text) / window.SEGbxml.decode(arrayBuffer)
 */
(function (global) {
  "use strict";

  var LENGTH_TO_M = {
    Meters: 1, Centimeters: 0.01, Millimeters: 0.001, Kilometers: 1000,
    Feet: 0.3048, Inches: 0.0254, Yards: 0.9144, Miles: 1609.344
  };
  var AREA_TO_M2 = {
    SquareMeters: 1, SquareCentimeters: 1e-4, SquareMillimeters: 1e-6, SquareKilometers: 1e6,
    SquareFeet: 0.09290304, SquareInches: 0.00064516, SquareYards: 0.83612736, SquareMiles: 2589988.110336
  };
  var LENGTH_KO = { Meters: "m", Centimeters: "cm", Millimeters: "mm", Kilometers: "km", Feet: "피트", Inches: "인치", Yards: "야드", Miles: "마일" };

  /** 화면에 그리는 외피 종류 (실내 경계면은 그리지 않음) */
  var DRAW_TYPES = {
    Roof: 1, ExteriorWall: 1, Shade: 1, SlabOnGrade: 1, RaisedFloor: 1, ExposedFloor: 1,
    UndergroundWall: 1, UndergroundSlab: 1
  };
  var FLOOR_TYPES = { SlabOnGrade: 1, InteriorFloor: 1, RaisedFloor: 1, UndergroundSlab: 1, ExposedFloor: 1 };

  /** UTF-8 / UTF-16(BOM 유무) 파일을 문자열로 */
  function decode(buffer) {
    var bytes = new Uint8Array(buffer);
    if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder("utf-16le").decode(bytes.subarray(2));
    if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder("utf-16be").decode(bytes.subarray(2));
    if (bytes.length >= 4 && bytes[0] === 0x3c && bytes[1] === 0x00) return new TextDecoder("utf-16le").decode(bytes);
    if (bytes.length >= 4 && bytes[0] === 0x00 && bytes[1] === 0x3c) return new TextDecoder("utf-16be").decode(bytes);
    return new TextDecoder("utf-8").decode(bytes);
  }

  function kids(el, name) {
    var out = [];
    for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) out.push(c);
    return out;
  }
  function kid(el, name) {
    for (var c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c;
    return null;
  }
  function all(root, name) {
    return Array.prototype.slice.call(root.getElementsByTagNameNS("*", name));
  }
  function num(el) {
    if (!el) return NaN;
    return parseFloat(el.textContent);
  }

  /** <PlanarGeometry><PolyLoop><CartesianPoint><Coordinate>… → [[x,y,z],…] (m) */
  function readLoop(owner, k) {
    var pg = kid(owner, "PlanarGeometry");
    if (!pg) return null;
    var loop = kid(pg, "PolyLoop");
    if (!loop) return null;
    var pts = [];
    kids(loop, "CartesianPoint").forEach(function (cp) {
      var c = kids(cp, "Coordinate").map(num);
      if (c.length >= 3 && isFinite(c[0]) && isFinite(c[1]) && isFinite(c[2])) pts.push([c[0] * k, c[1] * k, c[2] * k]);
    });
    if (pts.length > 3) {
      var a = pts[0], b = pts[pts.length - 1];
      if (Math.abs(a[0] - b[0]) < 1e-9 && Math.abs(a[1] - b[1]) < 1e-9 && Math.abs(a[2] - b[2]) < 1e-9) pts.pop();
    }
    return pts.length >= 3 ? pts : null;
  }

  /** Newell 법선 (크기 = 면적×2) */
  function newell(pts) {
    var nx = 0, ny = 0, nz = 0;
    for (var i = 0; i < pts.length; i++) {
      var p = pts[i], q = pts[(i + 1) % pts.length];
      nx += (p[1] - q[1]) * (p[2] + q[2]);
      ny += (p[2] - q[2]) * (p[0] + q[0]);
      nz += (p[0] - q[0]) * (p[1] + q[1]);
    }
    return [nx, ny, nz];
  }
  function polyInfo(pts) {
    var n = newell(pts);
    var len = Math.sqrt(n[0] * n[0] + n[1] * n[1] + n[2] * n[2]);
    var zs = pts.map(function (p) { return p[2]; });
    var zMin = Math.min.apply(null, zs), zMax = Math.max.apply(null, zs);
    var zAvg = zs.reduce(function (s, z) { return s + z; }, 0) / zs.length;
    return {
      area: len / 2,
      projected: Math.abs(n[2]) / 2,
      tiltDeg: len > 0 ? Math.acos(Math.min(1, Math.abs(n[2]) / len)) * 180 / Math.PI : 90,
      zMin: zMin, zMax: zMax, zAvg: zAvg
    };
  }

  /** 높이값들을 묶어 층 수를 센다 (tol m 이내는 같은 층) */
  function clusterLevels(values, tol) {
    var v = values.slice().sort(function (a, b) { return a - b; });
    var levels = [];
    v.forEach(function (z) {
      if (!levels.length || z - levels[levels.length - 1] > tol) levels.push(z);
    });
    return levels;
  }

  function bounds2d(polys2d) {
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
    polys2d.forEach(function (p) {
      p.forEach(function (q) {
        if (q[0] < minX) minX = q[0]; if (q[0] > maxX) maxX = q[0];
        if (q[1] < minY) minY = q[1]; if (q[1] > maxY) maxY = q[1];
      });
    });
    return { minX: minX, minY: minY, maxX: maxX, maxY: maxY };
  }

  /** 다각형들을 격자에 칠한다(겹침은 한 번만). 셀 중심이 다각형 안에 있으면 칠함 */
  function rasterize(polys2d, bb, cell) {
    var minX = bb.minX, minY = bb.minY;
    var nx = Math.ceil((bb.maxX - minX) / cell) + 1, ny = Math.ceil((bb.maxY - minY) / cell) + 1;
    var grid = new Uint8Array(nx * ny);
    var count = 0;
    polys2d.forEach(function (p) {
      var pyMin = Infinity, pyMax = -Infinity;
      p.forEach(function (q) { if (q[1] < pyMin) pyMin = q[1]; if (q[1] > pyMax) pyMax = q[1]; });
      var j0 = Math.max(0, Math.floor((pyMin - minY) / cell)), j1 = Math.min(ny - 1, Math.ceil((pyMax - minY) / cell));
      for (var j = j0; j <= j1; j++) {
        var y = minY + (j + 0.5) * cell;
        var xs = [];
        for (var i = 0; i < p.length; i++) {
          var a = p[i], b = p[(i + 1) % p.length];
          if ((a[1] <= y && b[1] > y) || (b[1] <= y && a[1] > y)) xs.push(a[0] + (y - a[1]) * (b[0] - a[0]) / (b[1] - a[1]));
        }
        xs.sort(function (u, v) { return u - v; });
        for (var k = 0; k + 1 < xs.length; k += 2) {
          var i0 = Math.max(0, Math.ceil((xs[k] - minX) / cell - 0.5)), i1 = Math.min(nx - 1, Math.floor((xs[k + 1] - minX) / cell - 0.5));
          for (var c = i0; c <= i1; c++) {
            var idx = j * nx + c;
            if (!grid[idx]) { grid[idx] = 1; count++; }
          }
        }
      }
    });
    return { grid: grid, nx: nx, ny: ny, count: count };
  }

  /** 건축면적: 지상부 바닥·지붕을 수평면에 투영해 겹침 없이 합친 면적 (격자 채우기 근사) */
  function footprintArea(polys2d) {
    if (!polys2d.length) return { area: 0, cell: 0 };
    var bb = bounds2d(polys2d);
    var span = Math.max(bb.maxX - bb.minX, bb.maxY - bb.minY);
    var cell = Math.max(0.05, span / 1000);
    var r = rasterize(polys2d, bb, cell);
    return { area: r.count * cell * cell, cell: cell };
  }

  /** 배치도용 건물 윤곽: 굵은 격자로 칠한 뒤 행마다 [x0, x1] 구간 목록으로 돌려준다 */
  function footprintPlan(polys2d) {
    if (!polys2d.length) return null;
    var bb = bounds2d(polys2d);
    var span = Math.max(bb.maxX - bb.minX, bb.maxY - bb.minY);
    var cell = Math.max(0.1, span / 160);
    var r = rasterize(polys2d, bb, cell);
    var rows = [];
    for (var j = 0; j < r.ny; j++) {
      var runs = [];
      var start = -1;
      for (var i = 0; i <= r.nx; i++) {
        var on = i < r.nx && r.grid[j * r.nx + i];
        if (on && start < 0) start = i;
        if (!on && start >= 0) { runs.push([bb.minX + start * cell, bb.minX + i * cell]); start = -1; }
      }
      rows.push(runs);
    }
    return { minX: bb.minX, minY: bb.minY, maxX: bb.minX + r.nx * cell, maxY: bb.minY + r.ny * cell, cell: cell, nx: r.nx, ny: r.ny, grid: r.grid, rows: rows, area: r.count * cell * cell };
  }

  function parse(text) {
    var doc = new DOMParser().parseFromString(text, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("XML 형식이 올바르지 않습니다.");
    var root = doc.documentElement;
    if (!root || root.localName !== "gbXML") throw new Error("gbXML 파일이 아닙니다 (최상위 요소가 gbXML이 아님).");

    var warnings = [];
    var lengthUnit = root.getAttribute("lengthUnit") || "Meters";
    var areaUnit = root.getAttribute("areaUnit") || "SquareMeters";
    var k = LENGTH_TO_M[lengthUnit];
    var ka = AREA_TO_M2[areaUnit];
    if (!k) { warnings.push("길이 단위 '" + lengthUnit + "'를 알 수 없어 m로 보았습니다."); k = 1; }
    if (!ka) { warnings.push("면적 단위 '" + areaUnit + "'를 알 수 없어 ㎡로 보았습니다."); ka = 1; }
    if (lengthUnit !== "Meters" && LENGTH_TO_M[lengthUnit]) warnings.push("길이 단위 " + (LENGTH_KO[lengthUnit] || lengthUnit) + " → m로 환산했습니다.");

    var buildings = all(root, "Building");
    var building = buildings[0] || null;
    var buildingName = "";
    if (building) {
      var nm = kid(building, "Name");
      buildingName = nm ? nm.textContent.trim() : (building.getAttribute("buildingType") || "");
    }
    /* 여러 동: 모든 Building에 면적이 적혀 있으면 합한다. 하나라도 없으면 실 면적 합으로 넘어간다 */
    var buildingArea = NaN;
    if (buildings.length) {
      var areas = buildings.map(function (bd) { return num(kid(bd, "Area")) * ka; });
      if (areas.every(function (v) { return isFinite(v) && v > 0; })) buildingArea = areas.reduce(function (x, y) { return x + y; }, 0);
    }
    if (buildings.length > 1) buildingName = buildingName + " 외 " + (buildings.length - 1) + "개 동";

    /* 표면 */
    var surfaces = [];
    var noGeometry = 0;
    all(root, "Surface").forEach(function (s) {
      var type = s.getAttribute("surfaceType") || "";
      var pts = readLoop(s, k);
      if (!pts) { noGeometry++; return; }
      var info = polyInfo(pts);
      var adj = kids(s, "AdjacentSpaceId").map(function (a) { return a.getAttribute("spaceIdRef"); }).filter(Boolean);
      var openings = [];
      kids(s, "Opening").forEach(function (o) {
        var op = readLoop(o, k);
        if (op) openings.push(op);
      });
      surfaces.push({ id: s.getAttribute("id") || "", type: type, pts: pts, info: info, adj: adj, openings: openings });
    });
    if (noGeometry) warnings.push("좌표(PlanarGeometry)가 없는 표면 " + noGeometry + "개는 제외했습니다.");
    if (!surfaces.length) throw new Error("표면 좌표를 찾지 못했습니다. PlanarGeometry가 들어 있는 gbXML인지 확인해 주세요.");

    /* 지면 높이: 지하 외벽 상단 → 지면 슬래브 → 가장 낮은 점 */
    var ugWalls = surfaces.filter(function (s) { return s.type === "UndergroundWall"; });
    var slabs = surfaces.filter(function (s) { return s.type === "SlabOnGrade"; });
    var groundZ, groundSource;
    if (ugWalls.length) {
      groundZ = Math.max.apply(null, ugWalls.map(function (s) { return s.info.zMax; }));
      groundSource = "지하 외벽 상단";
    } else if (slabs.length) {
      groundZ = Math.min.apply(null, slabs.map(function (s) { return s.info.zMin; }));
      groundSource = "지면 슬래브";
    } else {
      groundZ = Math.min.apply(null, surfaces.map(function (s) { return s.info.zMin; }));
      groundSource = "모델 최저점";
    }
    var TOL = 0.5;

    /* 실(Space)별 바닥 높이 = 그 실에 붙은 표면의 최저점 */
    var spaceMinZ = {};
    surfaces.forEach(function (s) {
      s.adj.forEach(function (id) {
        if (!(id in spaceMinZ) || s.info.zMin < spaceMinZ[id]) spaceMinZ[id] = s.info.zMin;
      });
    });
    var spaces = all(root, "Space").map(function (sp) {
      var id = sp.getAttribute("id") || "";
      return { id: id, area: num(kid(sp, "Area")) * ka, z: spaceMinZ[id] };
    });
    var spacesWithArea = spaces.filter(function (s) { return isFinite(s.area) && s.area > 0; });

    /* 연면적: 작성 프로그램이 기재한 건물 면적 → 실 면적 합 → 바닥 표면 합 순으로 사용.
       실 목록에는 천장 속 공간(plenum)이 섞이는 경우가 있어 기재 면적을 우선한다. */
    var gfa = { total: NaN, above: NaN, below: NaN, source: "" };
    var spAbove = 0, spBelow = 0, spUnknown = 0;
    spacesWithArea.forEach(function (s) {
      if (s.z == null || !isFinite(s.z)) spUnknown += s.area;
      else if (s.z < groundZ - TOL) spBelow += s.area;
      else spAbove += s.area;
    });
    var spaceSum = spAbove + spBelow + spUnknown;
    var floorAbove = 0, floorBelow = 0, floorCount = 0;
    surfaces.forEach(function (s) {
      if (!FLOOR_TYPES[s.type]) return;
      floorCount++;
      if (s.info.zAvg < groundZ - TOL) floorBelow += s.info.projected; else floorAbove += s.info.projected;
    });
    var belowShare = NaN;
    if (spaceSum > 0) belowShare = spBelow / spaceSum;
    else if (floorAbove + floorBelow > 0) belowShare = floorBelow / (floorAbove + floorBelow);

    if (isFinite(buildingArea) && buildingArea > 0) {
      gfa.total = buildingArea;
      gfa.source = buildings.length > 1 ? "건물(Building) " + buildings.length + "개 동에 기재된 면적 합" : "건물(Building)에 기재된 면적";
      if (spaceSum > 0) {
        var diff = Math.abs(spaceSum - buildingArea) / buildingArea;
        if (diff > 0.05) warnings.push("실(Space) " + spacesWithArea.length + "개의 면적 합(" + Math.round(spaceSum).toLocaleString("ko-KR") + "㎡)은 기재 면적과 " + Math.round(diff * 100) + "% 다릅니다. 천장 속 공간 등이 섞였을 수 있어 기재 면적을 썼습니다.");
      }
    } else if (spaceSum > 0) {
      gfa.total = spaceSum;
      gfa.source = "실(Space) " + spacesWithArea.length + "개 면적 합";
      if (spUnknown > 0) warnings.push("높이를 알 수 없는 실 면적 " + Math.round(spUnknown).toLocaleString("ko-KR") + "㎡는 지상으로 보았습니다.");
    } else if (floorCount) {
      gfa.total = floorAbove + floorBelow;
      gfa.source = "바닥 표면 " + floorCount + "개 면적 합";
    }
    if (isFinite(gfa.total)) {
      if (!isFinite(belowShare)) belowShare = 0;
      gfa.below = gfa.total * belowShare;
      gfa.above = gfa.total - gfa.below;
    }
    if (!isFinite(gfa.total)) warnings.push("연면적을 구할 정보(실 면적, 건물 면적, 바닥 표면)가 없습니다.");

    /* 옥상면적: 지붕 표면 중 지면 높이 지붕(데크)·60° 넘는 경사면 제외 */
    var roofAll = 0, roofTop = 0, roofProjected = 0, roofGround = 0, roofSteep = 0, roofCount = 0;
    surfaces.forEach(function (s) {
      if (s.type !== "Roof") return;
      roofAll += s.info.area;
      if (s.info.zAvg - groundZ < 1.0) { roofGround += s.info.area; return; }
      if (s.info.tiltDeg > 60) { roofSteep += s.info.area; return; }
      roofCount++;
      roofTop += s.info.area;
      roofProjected += s.info.projected;
      s.isRooftop = true;
    });
    if (roofGround > 0.5) warnings.push("지면 높이의 지붕 " + Math.round(roofGround).toLocaleString("ko-KR") + "㎡(데크 등)는 옥상면적에서 뺐습니다.");
    if (roofSteep > 0.5) warnings.push("60°보다 가파른 지붕 " + Math.round(roofSteep).toLocaleString("ko-KR") + "㎡는 옥상면적에서 뺐습니다.");
    if (!roofCount) warnings.push("옥상으로 쓸 지붕(Roof) 표면이 없습니다.");

    /* 건축면적: 지상부(지면 슬래브·지상층 바닥·옥상 지붕)의 수평 투영. 지하·지면 높이 데크·차양은 제외 */
    var fpPolys = [];
    surfaces.forEach(function (s) {
      var horizontalish = s.info.projected > 0.01 && s.info.tiltDeg < 80;
      if (!horizontalish) return;
      var take = false;
      if (s.type === "SlabOnGrade" || s.type === "RaisedFloor" || s.type === "ExposedFloor" || s.type === "InteriorFloor") take = s.info.zAvg >= groundZ - TOL;
      else if (s.type === "Roof") take = s.info.zAvg - groundZ >= 1.0;
      if (take) fpPolys.push(s.pts.map(function (q) { return [q[0], q[1]]; }));
    });
    var fp = footprintArea(fpPolys);
    if (!fpPolys.length) warnings.push("지상부 바닥·지붕 표면이 없어 건축면적을 구하지 못했습니다.");

    /* 층수·높이 */
    var levels;
    var storeys = all(root, "BuildingStorey");
    var storeyLevels = storeys.map(function (st) { return num(kid(st, "Level")) * k; }).filter(isFinite);
    if (storeyLevels.length) {
      levels = clusterLevels(storeyLevels, 2.0);
    } else {
      var zs = spaces.map(function (s) { return s.z; }).filter(function (z) { return z != null && isFinite(z); });
      if (!zs.length) zs = surfaces.filter(function (s) { return FLOOR_TYPES[s.type]; }).map(function (s) { return s.info.zAvg; });
      levels = clusterLevels(zs, 2.0);
    }
    var floorsAbove = levels.filter(function (z) { return z >= groundZ - TOL; }).length;
    if (roofCount && floorsAbove > 0 && isFinite(gfa.above) && gfa.above > 0) {
      var plate = gfa.above / floorsAbove;
      if (roofTop < plate * 0.3) warnings.push("옥상면적이 층당 평균 바닥면적(" + Math.round(plate).toLocaleString("ko-KR") + "㎡)의 30%도 안 됩니다. 모델에서 지붕이 다른 종류로 분류됐는지 확인해 주세요.");
    }
    var floorsBelow = levels.length - floorsAbove;
    var maxZ = Math.max.apply(null, surfaces.filter(function (s) { return s.type !== "Shade"; }).map(function (s) { return s.info.zMax; }));

    /* 표시용 다각형 */
    var draw = surfaces.filter(function (s) { return DRAW_TYPES[s.type]; }).map(function (s) {
      return { type: s.type, pts: s.pts, openings: s.openings, rooftop: !!s.isRooftop, below: s.info.zMax <= groundZ + 0.05 };
    });
    if (!draw.length) draw = surfaces.map(function (s) { return { type: s.type, pts: s.pts, openings: [], rooftop: false, below: false }; });

    return {
      name: buildingName,
      buildingCount: buildings.length,
      lengthUnit: lengthUnit,
      areaUnit: areaUnit,
      groundZ: groundZ,
      groundSource: groundSource,
      gfa: gfa,
      buildingArea: buildingArea,
      floorSurfaceArea: floorAbove + floorBelow,
      footprintArea: fp.area,
      footprintCell: fp.cell,
      footprintPlan: footprintPlan(fpPolys),
      rooftopArea: roofTop,
      rooftopProjected: roofProjected,
      roofAll: roofAll,
      floorsAbove: floorsAbove,
      floorsBelow: floorsBelow,
      height: maxZ - groundZ,
      surfaceCount: surfaces.length,
      spaceCount: spaces.length,
      polygons: draw,
      warnings: warnings
    };
  }

  global.SEGbxml = { parse: parse, decode: decode };
})(window);
