/* 건물 형상 3D 보기 (Canvas 2D, 외부 라이브러리 없음)
 * - 좌우로 끌어 회전, 마우스는 위아래로 기울기 조절
 * - 사용자가 만지기 전까지 천천히 회전 (동작 줄이기 설정이면 회전하지 않음)
 * window.SEViewer3D.create(canvas) → { setModel(model), clear(), destroy() }
 */
(function (global) {
  "use strict";

  var STYLE = {
    Roof: { fill: [226, 204, 162], alpha: 1 },
    RoofOther: { fill: [196, 190, 176], alpha: 1 },
    ExteriorWall: { fill: [205, 211, 216], alpha: 1 },
    Shade: { fill: [150, 160, 168], alpha: 0.55 },
    SlabOnGrade: { fill: [184, 178, 165], alpha: 1 },
    RaisedFloor: { fill: [184, 178, 165], alpha: 1 },
    ExposedFloor: { fill: [184, 178, 165], alpha: 1 },
    UndergroundWall: { fill: [141, 133, 119], alpha: 0.35 },
    UndergroundSlab: { fill: [141, 133, 119], alpha: 0.35 },
    Opening: { fill: [92, 140, 158], alpha: 0.9 },
    Other: { fill: [190, 190, 190], alpha: 0.8 }
  };
  var MAX_POLYS_WITH_OPENINGS = 6000;

  function create(canvas) {
    var ctx = canvas.getContext("2d");
    var model = null;
    var polys = [];
    var center = [0, 0, 0];
    var radius = 1;
    var groundZ = 0;
    var yaw = -0.6;
    var pitch = 0.5;
    var autoRotate = true;
    var raf = 0;
    var visible = true;
    var reduceMotion = global.matchMedia && global.matchMedia("(prefers-reduced-motion: reduce)").matches;
    var drag = null;
    var zoom = 1;

    function resize() {
      var dpr = Math.min(global.devicePixelRatio || 1, 2);
      var w = canvas.clientWidth, h = canvas.clientHeight;
      if (canvas.width !== Math.round(w * dpr) || canvas.height !== Math.round(h * dpr)) {
        canvas.width = Math.round(w * dpr);
        canvas.height = Math.round(h * dpr);
      }
      return dpr;
    }

    function setModel(m) {
      model = m;
      polys = [];
      if (!m || !m.polygons || !m.polygons.length) { draw(); return; }
      var minX = Infinity, minY = Infinity, minZ = Infinity, maxX = -Infinity, maxY = -Infinity, maxZ = -Infinity;
      m.polygons.concat(m.ground ? [{ pts: m.ground }] : []).forEach(function (p) {
        p.pts.forEach(function (q) {
          if (q[0] < minX) minX = q[0]; if (q[0] > maxX) maxX = q[0];
          if (q[1] < minY) minY = q[1]; if (q[1] > maxY) maxY = q[1];
          if (q[2] < minZ) minZ = q[2]; if (q[2] > maxZ) maxZ = q[2];
        });
      });
      center = [(minX + maxX) / 2, (minY + maxY) / 2, (minZ + maxZ) / 2];
      radius = Math.max(1, Math.sqrt(Math.pow(maxX - minX, 2) + Math.pow(maxY - minY, 2) + Math.pow(maxZ - minZ, 2)) / 2);
      groundZ = isFinite(m.groundZ) ? m.groundZ : minZ;
      var withOpenings = m.polygons.length <= MAX_POLYS_WITH_OPENINGS;
      m.polygons.forEach(function (p) {
        /* color가 있으면 종류별 색 대신 그 색으로(일사량·설치 위치 표시용) */
        var st = p.color ? { fill: p.color, alpha: p.alpha == null ? 1 : p.alpha } :
          (p.type === "Roof" ? (p.rooftop ? STYLE.Roof : STYLE.RoofOther) : (STYLE[p.type] || STYLE.Other));
        polys.push({
          pts: p.pts, style: st, openings: withOpenings && p.openings ? p.openings : [], normal: unitNormal(p.pts),
          stroke: p.stroke === undefined ? "rgba(16, 33, 46, 0.35)" : p.stroke,
          layer: p.layer || 0, flat: !!p.flat
        });
      });
      /* 지면: 주어지면 그대로(대지 경계), 아니면 건물 외곽보다 조금 넓은 사각형 */
      if (m.ground) {
        ground = m.ground;
      } else {
        var pad = Math.max(maxX - minX, maxY - minY) * 0.15 + 2;
        ground = [[minX - pad, minY - pad, groundZ], [maxX + pad, minY - pad, groundZ], [maxX + pad, maxY + pad, groundZ], [minX - pad, maxY + pad, groundZ]];
      }
      groundFill = m.groundColor || "rgba(205, 214, 196, 0.55)";
      groundStroke = m.groundStroke || null;
      yaw = isFinite(m.yaw) ? m.yaw : -0.6;
      pitch = isFinite(m.pitch) ? m.pitch : 0.5;
      zoom = isFinite(m.zoom) ? m.zoom : 1;
      autoRotate = !reduceMotion && m.autoRotate !== false;
      schedule();
    }
    var ground = null;
    var groundFill = "rgba(205, 214, 196, 0.55)";
    var groundStroke = null;

    function unitNormal(pts) {
      var nx = 0, ny = 0, nz = 0;
      for (var i = 0; i < pts.length; i++) {
        var p = pts[i], q = pts[(i + 1) % pts.length];
        nx += (p[1] - q[1]) * (p[2] + q[2]);
        ny += (p[2] - q[2]) * (p[0] + q[0]);
        nz += (p[0] - q[0]) * (p[1] + q[1]);
      }
      var l = Math.sqrt(nx * nx + ny * ny + nz * nz) || 1;
      return [nx / l, ny / l, nz / l];
    }

    function draw() {
      var dpr = resize();
      var W = canvas.width, H = canvas.height;
      ctx.setTransform(1, 0, 0, 1, 0, 0);
      ctx.clearRect(0, 0, W, H);
      if (!polys.length) return;

      var cy = Math.cos(yaw), sy = Math.sin(yaw), cp = Math.cos(pitch), sp = Math.sin(pitch);
      var dist = radius * 3.2;
      var focal = Math.min(W, H) * 1.25 * zoom;
      /* 월드(z 위) → 카메라: yaw로 z축 회전, pitch로 내려다봄 */
      function project(q) {
        var x = q[0] - center[0], y = q[1] - center[1], z = q[2] - center[2];
        var x1 = x * cy - y * sy;
        var y1 = x * sy + y * cy;
        var depth = y1 * cp - z * sp;
        var up = y1 * sp + z * cp;
        var d = dist + depth;
        var s = focal / Math.max(d, radius * 0.2);
        return [W / 2 + x1 * s, H / 2 - up * s + H * 0.04, d];
      }
      /* 조명 방향(카메라 기준 고정 → 월드로 근사) */
      var light = [0.35 * cy + 0.6 * sy, -0.35 * sy + 0.6 * cy, 0.72];

      function poly2d(pts) {
        var out = new Array(pts.length);
        var dsum = 0;
        for (var i = 0; i < pts.length; i++) { out[i] = project(pts[i]); dsum += out[i][2]; }
        out.depth = dsum / pts.length;
        return out;
      }
      function fillPath(p2) {
        ctx.beginPath();
        ctx.moveTo(p2[0][0], p2[0][1]);
        for (var i = 1; i < p2.length; i++) ctx.lineTo(p2[i][0], p2[i][1]);
        ctx.closePath();
      }

      if (ground) {
        var g2 = poly2d(ground);
        fillPath(g2);
        ctx.fillStyle = groundFill;
        ctx.fill();
        if (groundStroke) {
          ctx.setLineDash([5 * dpr, 4 * dpr]);
          ctx.lineWidth = 1.2 * dpr;
          ctx.strokeStyle = groundStroke;
          ctx.stroke();
          ctx.setLineDash([]);
        }
      }

      /* layer가 음수인 면(지면 높이의 데크·천공 표시)은 먼저 그리고, 나머지는 먼 것부터 */
      var list = polys.map(function (p) { var p2 = poly2d(p.pts); return { p: p, p2: p2, depth: p2.depth }; });
      list.sort(function (a, b) { return (a.p.layer - b.p.layer) || (b.depth - a.depth); });
      ctx.lineJoin = "round";
      ctx.lineWidth = Math.max(0.6, 0.8 * dpr);
      for (var i = 0; i < list.length; i++) {
        var it = list[i];
        var n = it.p.normal;
        var lit = Math.abs(n[0] * light[0] + n[1] * light[1] + n[2] * light[2]);
        var shade = it.p.flat ? 1 : 0.62 + 0.38 * Math.min(1, lit);
        var c = it.p.style.fill;
        ctx.globalAlpha = it.p.style.alpha;
        fillPath(it.p2);
        ctx.fillStyle = "rgb(" + Math.round(c[0] * shade) + "," + Math.round(c[1] * shade) + "," + Math.round(c[2] * shade) + ")";
        ctx.fill();
        if (it.p.stroke) {
          ctx.strokeStyle = it.p.stroke;
          ctx.stroke();
        }
        var ops = it.p.openings;
        for (var j = 0; j < ops.length; j++) {
          var o2 = poly2d(ops[j]);
          fillPath(o2);
          var oc = STYLE.Opening.fill;
          ctx.globalAlpha = STYLE.Opening.alpha * it.p.style.alpha;
          ctx.fillStyle = "rgb(" + Math.round(oc[0] * shade) + "," + Math.round(oc[1] * shade) + "," + Math.round(oc[2] * shade) + ")";
          ctx.fill();
        }
      }
      ctx.globalAlpha = 1;
    }

    function frame() {
      raf = 0;
      if (autoRotate) yaw += 0.006;
      draw();
      if (autoRotate && visible) schedule();
    }
    function schedule() {
      if (!raf) raf = global.requestAnimationFrame(frame);
    }

    function onDown(e) {
      if (!polys.length) return;
      autoRotate = false;
      drag = { x: e.clientX, y: e.clientY, yaw: yaw, pitch: pitch, id: e.pointerId };
      try { canvas.setPointerCapture(e.pointerId); } catch (err) {}
    }
    function onMove(e) {
      if (!drag || e.pointerId !== drag.id) return;
      yaw = drag.yaw + (e.clientX - drag.x) * 0.012;
      if (e.pointerType === "mouse") pitch = Math.max(0.08, Math.min(1.45, drag.pitch + (e.clientY - drag.y) * 0.008));
      schedule();
    }
    function onUp() { drag = null; }
    function onKey(e) {
      if (!polys.length) return;
      var step = 0.15;
      if (e.key === "ArrowLeft") yaw -= step;
      else if (e.key === "ArrowRight") yaw += step;
      else if (e.key === "ArrowUp") pitch = Math.min(1.45, pitch + step);
      else if (e.key === "ArrowDown") pitch = Math.max(0.08, pitch - step);
      else return;
      e.preventDefault();
      autoRotate = false;
      schedule();
    }
    canvas.addEventListener("pointerdown", onDown);
    canvas.addEventListener("pointermove", onMove);
    canvas.addEventListener("pointerup", onUp);
    canvas.addEventListener("pointercancel", onUp);
    canvas.addEventListener("keydown", onKey);
    var onResize = function () { schedule(); };
    global.addEventListener("resize", onResize);
    var io = null;
    if (global.IntersectionObserver) {
      io = new IntersectionObserver(function (entries) {
        visible = entries[0].isIntersecting && canvas.offsetParent !== null;
        if (visible) schedule();
      });
      io.observe(canvas);
    }

    return {
      setModel: setModel,
      clear: function () { setModel(null); },
      redraw: schedule,
      destroy: function () {
        if (raf) global.cancelAnimationFrame(raf);
        global.removeEventListener("resize", onResize);
        if (io) io.disconnect();
      }
    };
  }

  global.SEViewer3D = { create: create };
})(window);
