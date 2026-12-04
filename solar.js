/* 일사·음영 개략 분석 (외부 라이브러리 없음)
 * - 태양 위치: 서울(북위 37.5665°, 동경 126.978°, 한국 표준시), 매월 1일·16일(24일) × 24시간(매시 30분) = 576개
 * - 하늘 확산: 위쪽 반구 64방향(같은 입체각)으로 하늘이 보이는 정도를 구함
 * - 음영: 방향마다 그림자 지도(깊이 버퍼)를 만들어, 옥상·외벽 셀 중심이 다른 면에 가려지는지 판정 (여러 동 모두 포함)
 * - 일사량 환산: 수평면 연간 1,300 kWh/㎡(직달 650 + 산란 650) 가정. 직달은 맑은 날 모형(Meinel)의 시간 분포로 나눔.
 *   지면 반사(알베도 0.2)는 가림 없이 더함
 * - 좌표: 모델의 +x = 동쪽, +y = 북쪽, +z = 위 로 가정
 * window.SESolar.analyze(model, { onProgress, onDone }) → { cancel() }
 */
(function (global) {
  "use strict";

  var LAT = 37.5665, LON = 126.978, TZ = 9;
  var REF_HORIZONTAL = 1300;   /* kWh/㎡·yr */
  var BEAM_SHARE = 0.5;
  var ALBEDO = 0.2;
  var SKY_DIRS = 64;
  var DAYS = [];               /* 매월 1일, 16일 → 연중 일수 */
  (function () {
    var start = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334];
    for (var m = 0; m < 12; m++) { DAYS.push(start[m] + 1); DAYS.push(start[m] + 16); }
  })();

  function rad(d) { return d * Math.PI / 180; }

  /** NOAA 근사식. 반환: 태양 방향 단위벡터(동,북,위)와 고도(rad) */
  function sunPosition(doy, hourLocal) {
    var g = 2 * Math.PI / 365 * (doy - 1 + (hourLocal - 12) / 24);
    var eqt = 229.18 * (0.000075 + 0.001868 * Math.cos(g) - 0.032077 * Math.sin(g) - 0.014615 * Math.cos(2 * g) - 0.040849 * Math.sin(2 * g));
    var decl = 0.006918 - 0.399912 * Math.cos(g) + 0.070257 * Math.sin(g) - 0.006758 * Math.cos(2 * g) + 0.000907 * Math.sin(2 * g) - 0.002697 * Math.cos(3 * g) + 0.00148 * Math.sin(3 * g);
    var tst = hourLocal * 60 + eqt + 4 * LON - 60 * TZ;
    var ha = rad(tst / 4 - 180);
    var lat = rad(LAT);
    var cz = Math.sin(lat) * Math.sin(decl) + Math.cos(lat) * Math.cos(decl) * Math.cos(ha);
    cz = Math.max(-1, Math.min(1, cz));
    var alt = Math.PI / 2 - Math.acos(cz);
    /* 방위: 북=0, 시계 방향 */
    var sz = Math.sqrt(Math.max(0, 1 - cz * cz));
    var caz = sz > 1e-9 ? (Math.sin(lat) * cz - Math.sin(decl)) / (Math.cos(lat) * sz) : 1;
    caz = Math.max(-1, Math.min(1, caz));
    var az = Math.acos(caz);               /* 남=0 기준 각 */
    az = ha > 0 ? Math.PI + az : Math.PI - az; /* 북=0 시계 방향 */
    var ca = Math.cos(alt);
    return { dir: [Math.sin(az) * ca, Math.cos(az) * ca, Math.sin(alt)], alt: alt };
  }

  /** 맑은 날 직달 일사(W/㎡), Meinel 모형 */
  function clearDni(alt) {
    var zen = 90 - alt * 180 / Math.PI;
    var am = 1 / (Math.cos(rad(zen)) + 0.50572 * Math.pow(96.07995 - zen, -1.6364));
    return 1353 * Math.pow(0.7, Math.pow(am, 0.678));
  }

  function sunSamples() {
    var list = [];
    var w = 365 / DAYS.length; /* 표본 하루가 대표하는 날 수 (시간 가중 1h) */
    DAYS.forEach(function (d) {
      for (var h = 0; h < 24; h++) {
        var s = sunPosition(d, h + 0.5);
        if (s.alt <= rad(1)) continue;
        list.push({ dir: s.dir, dni: clearDni(s.alt), weight: w, day: d, hour: h });
      }
    });
    return list;
  }

  function skyDirections(n) {
    var list = [];
    var ga = Math.PI * (3 - Math.sqrt(5));
    for (var i = 0; i < n; i++) {
      var z = 1 - (i + 0.5) / n; /* 위쪽 반구에서 같은 입체각 */
      var r = Math.sqrt(1 - z * z);
      var t = ga * i;
      list.push([r * Math.cos(t), r * Math.sin(t), z]);
    }
    return list;
  }

  function sub(a, b) { return [a[0] - b[0], a[1] - b[1], a[2] - b[2]]; }
  function dot(a, b) { return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]; }
  function cross(a, b) { return [a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0]]; }
  function norm(a) { var l = Math.sqrt(dot(a, a)) || 1; return [a[0] / l, a[1] / l, a[2] / l]; }

  function newell(pts) {
    var nx = 0, ny = 0, nz = 0;
    for (var i = 0; i < pts.length; i++) {
      var p = pts[i], q = pts[(i + 1) % pts.length];
      nx += (p[1] - q[1]) * (p[2] + q[2]);
      ny += (p[2] - q[2]) * (p[0] + q[0]);
      nz += (p[0] - q[0]) * (p[1] + q[1]);
    }
    return norm([nx, ny, nz]);
  }

  function inPoly2(x, y, poly) {
    var c = false;
    for (var i = 0, j = poly.length - 1; i < poly.length; j = i++) {
      var a = poly[i], b = poly[j];
      if ((a[1] > y) !== (b[1] > y) && x < (b[0] - a[0]) * (y - a[1]) / (b[1] - a[1]) + a[0]) c = !c;
    }
    return c;
  }

  function planeBasis(n) {
    var u;
    if (Math.abs(n[2]) < 0.9) u = norm(cross([0, 0, 1], n));
    else u = norm(sub([1, 0, 0], [n[0] * n[0], n[0] * n[1], n[0] * n[2]]));
    return { u: u, v: cross(n, u) };
  }

  /** 받는 면(옥상·지상 외벽)을 셀로 나눈다 */
  function buildCells(model, roofCell, wallCell) {
    var cells = [];
    model.polygons.forEach(function (p, pi) {
      var kind = null;
      if (p.type === "Roof" && p.rooftop) kind = "roof";
      else if (p.type === "ExteriorWall" && !p.below) kind = "wall";
      if (!kind) return;
      var n = newell(p.pts);
      if (kind === "roof" && n[2] < 0) n = [-n[0], -n[1], -n[2]];
      var b = planeBasis(n);
      var o = p.pts[0];
      function uv(q) { var d = sub(q, o); return [dot(d, b.u), dot(d, b.v)]; }
      var poly = p.pts.map(uv);
      var ops = (p.openings || []).map(function (op) { return op.map(uv); });
      var minU = Infinity, maxU = -Infinity, minV = Infinity, maxV = -Infinity;
      poly.forEach(function (q) { minU = Math.min(minU, q[0]); maxU = Math.max(maxU, q[0]); minV = Math.min(minV, q[1]); maxV = Math.max(maxV, q[1]); });
      var size = kind === "roof" ? roofCell : wallCell;
      var nu = Math.max(1, Math.round((maxU - minU) / size)), nv = Math.max(1, Math.round((maxV - minV) / size));
      var su = (maxU - minU) / nu, sv = (maxV - minV) / nv;
      if (su <= 0 || sv <= 0) return;
      function P(u, v) { return [o[0] + b.u[0] * u + b.v[0] * v, o[1] + b.u[1] * u + b.v[1] * v, o[2] + b.u[2] * u + b.v[2] * v]; }
      for (var j = 0; j < nv; j++) {
        for (var i = 0; i < nu; i++) {
          var u0 = minU + i * su, v0 = minV + j * sv;
          var cu = u0 + su / 2, cv = v0 + sv / 2;
          if (!inPoly2(cu, cv, poly)) continue;
          var win = 0;
          if (ops.length) {
            for (var a = 0; a < 3; a++) for (var c = 0; c < 3; c++) {
              var x = u0 + su * (a + 0.5) / 3, y = v0 + sv * (c + 0.5) / 3;
              for (var k = 0; k < ops.length; k++) if (inPoly2(x, y, ops[k])) { win++; break; }
            }
          }
          cells.push({
            poly: pi,
            kind: kind,
            pts: [P(u0, v0), P(u0 + su, v0), P(u0 + su, v0 + sv), P(u0, v0 + sv)],
            center: P(cu, cv),
            normal: n,
            area: su * sv,
            windowFrac: win / 9,
            beam: 0,
            sky: 0
          });
        }
      }
    });
    return cells;
  }

  /** 가리는 면: 지상에 걸친 외피(지하 전용 면 제외) */
  function buildOccluders(model) {
    var occ = [];
    model.polygons.forEach(function (p) {
      if (p.below) return;
      if (p.type === "UndergroundWall" || p.type === "UndergroundSlab") return;
      var n = newell(p.pts);
      occ.push({ pts: p.pts, n: n, k: dot(n, p.pts[0]) });
    });
    return occ;
  }

  /** 방향 d(가려지는 쪽에서 광원 쪽으로)에 대한 그림자 지도 */
  function shadowMap(occ, d, res, buf) {
    var eu = Math.abs(d[2]) > 0.99 ? [1, 0, 0] : norm(cross([0, 0, 1], d));
    var ev = cross(d, eu);
    var minU = Infinity, maxU = -Infinity, minV = Infinity, maxV = -Infinity;
    var proj = new Array(occ.length);
    for (var i = 0; i < occ.length; i++) {
      var pts = occ[i].pts;
      var pp = new Array(pts.length);
      for (var j = 0; j < pts.length; j++) {
        var u = dot(pts[j], eu), v = dot(pts[j], ev);
        pp[j] = [u, v];
        if (u < minU) minU = u; if (u > maxU) maxU = u;
        if (v < minV) minV = v; if (v > maxV) maxV = v;
      }
      proj[i] = pp;
    }
    var span = Math.max(maxU - minU, maxV - minV) || 1;
    var s = (res - 1) / span;
    buf.fill(-Infinity);
    for (i = 0; i < occ.length; i++) {
      var o = occ[i];
      var den = dot(o.n, d);
      if (Math.abs(den) < 1e-3) continue;
      var a = dot(o.n, eu), b = dot(o.n, ev);
      var q = proj[i];
      var P = new Array(q.length);
      var y0 = Infinity, y1 = -Infinity;
      for (j = 0; j < q.length; j++) {
        P[j] = [(q[j][0] - minU) * s, (q[j][1] - minV) * s];
        if (P[j][1] < y0) y0 = P[j][1];
        if (P[j][1] > y1) y1 = P[j][1];
      }
      var r0 = Math.max(0, Math.ceil(y0 - 0.5)), r1 = Math.min(res - 1, Math.floor(y1 - 0.5));
      for (var r = r0; r <= r1; r++) {
        var y = r + 0.5;
        var xs = [];
        for (j = 0; j < P.length; j++) {
          var A = P[j], B = P[(j + 1) % P.length];
          if ((A[1] <= y && B[1] > y) || (B[1] <= y && A[1] > y)) xs.push(A[0] + (y - A[1]) * (B[0] - A[0]) / (B[1] - A[1]));
        }
        if (xs.length < 2) continue;
        xs.sort(function (m, n) { return m - n; });
        var vv = minV + y / s;
        for (var k = 0; k + 1 < xs.length; k += 2) {
          var c0 = Math.max(0, Math.ceil(xs[k] - 0.5)), c1 = Math.min(res - 1, Math.floor(xs[k + 1] - 0.5));
          for (var c = c0; c <= c1; c++) {
            var uu = minU + (c + 0.5) / s;
            var w = (o.k - uu * a - vv * b) / den;
            var idx = r * res + c;
            if (w > buf[idx]) buf[idx] = w;
          }
        }
      }
    }
    return { eu: eu, ev: ev, minU: minU, minV: minV, s: s, res: res, buf: buf, bias: 1.5 / s + 0.2 };
  }

  /** 셀이 방향 d에서 보이는지 (자기 면 바로 앞 0.15 m 점으로 판정) */
  function visible(map, cell, d) {
    var p = cell.center, n = cell.normal;
    var q = [p[0] + n[0] * 0.15, p[1] + n[1] * 0.15, p[2] + n[2] * 0.15];
    var c = Math.floor((dot(q, map.eu) - map.minU) * map.s);
    var r = Math.floor((dot(q, map.ev) - map.minV) * map.s);
    if (c < 0 || r < 0 || c >= map.res || r >= map.res) return true;
    return map.buf[r * map.res + c] <= dot(q, d) + map.bias;
  }

  function analyze(model, opts) {
    opts = opts || {};
    var cancelled = false;
    var minX = Infinity, minY = Infinity, minZ = Infinity, maxX = -Infinity, maxY = -Infinity, maxZ = -Infinity;
    model.polygons.forEach(function (p) {
      if (p.below) return;
      p.pts.forEach(function (q) {
        minX = Math.min(minX, q[0]); maxX = Math.max(maxX, q[0]);
        minY = Math.min(minY, q[1]); maxY = Math.max(maxY, q[1]);
        minZ = Math.min(minZ, q[2]); maxZ = Math.max(maxZ, q[2]);
      });
    });
    var span = Math.max(maxX - minX, maxY - minY, maxZ - minZ, 1);
    /* 셀 크기: 옥상 약 2 m, 외벽 약 3 m (큰 모델은 더 크게) */
    var roofCell = Math.min(8, Math.max(2, span / 40));
    var wallCell = roofCell * 1.5;
    var cells = buildCells(model, roofCell, wallCell);
    while (cells.length > 6000) {
      roofCell *= 1.4;
      wallCell *= 1.4;
      cells = buildCells(model, roofCell, wallCell);
    }
    var occ = buildOccluders(model);
    var res = occ.length > 3000 ? 192 : 256;
    var buf = new Float32Array(res * res);
    var suns = sunSamples();
    var skies = skyDirections(SKY_DIRS);
    var beamRef = 0;
    suns.forEach(function (s) { beamRef += s.dni * s.dir[2] * s.weight; });
    var kBeam = REF_HORIZONTAL * BEAM_SHARE * 1000 / beamRef; /* W·h → kWh 환산 포함 배율 */
    var jobs = suns.map(function (s) { return { d: s.dir, sun: s }; }).concat(skies.map(function (d) { return { d: d, sky: true }; }));
    var idx = 0;
    var t0 = Date.now();

    function step() {
      if (cancelled) return;
      var until = Date.now() + 24;
      while (idx < jobs.length && Date.now() < until) {
        var job = jobs[idx++];
        var d = job.d;
        var facing = [];
        for (var i = 0; i < cells.length; i++) if (dot(cells[i].normal, d) > 1e-4) facing.push(i);
        if (facing.length) {
          var map = shadowMap(occ, d, res, buf);
          for (var f = 0; f < facing.length; f++) {
            var cell = cells[facing[f]];
            if (!visible(map, cell, d)) continue;
            var cosi = dot(cell.normal, d);
            if (job.sky) cell.sky += cosi;
            else cell.beam += job.sun.dni * cosi * job.sun.weight;
          }
        }
      }
      if (opts.onProgress) opts.onProgress(idx / jobs.length);
      if (idx < jobs.length) { setTimeout(step, 0); return; }
      finish();
    }

    function finish() {
      var diffuseH = REF_HORIZONTAL * (1 - BEAM_SHARE);
      cells.forEach(function (c) {
        var beam = c.beam * kBeam / 1000;
        var diffuse = diffuseH * (2 / SKY_DIRS) * c.sky;
        var refl = ALBEDO * REF_HORIZONTAL * (1 - c.normal[2]) / 2;
        c.annual = beam + diffuse + refl;
        c.ratio = c.annual / REF_HORIZONTAL;
        delete c.beam;
        delete c.sky;
      });
      if (opts.onDone) opts.onDone({
        cells: cells,
        reference: REF_HORIZONTAL,
        roofCell: roofCell,
        wallCell: wallCell,
        sunCount: DAYS.length * 24,
        sunUp: suns.length,
        skyCount: SKY_DIRS,
        ms: Date.now() - t0
      });
    }

    setTimeout(step, 0);
    return { cancel: function () { cancelled = true; } };
  }

  global.SESolar = { analyze: analyze, sunPosition: sunPosition, REFERENCE: REF_HORIZONTAL, newell: newell };
})(window);
