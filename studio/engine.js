/* ============================================================
 * Liquid Glass Renderer — WebGL2, 零依赖
 * iOS 26 风格液态玻璃：曲面折射 / 色散 / 背景模糊 / 边缘高光
 * ============================================================ */
(function (global) {
  'use strict';

  const VERT = `#version 300 es
precision highp float;
layout(location=0) in vec2 aPos;
out vec2 vUv;
void main(){ vUv = aPos * 0.5 + 0.5; gl_Position = vec4(aPos, 0.0, 1.0); }`;

  /* ---------- 背景拷贝 ---------- */
  const FRAG_BG = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uTex;
void main(){ o = texture(uTex, vUv); }`;

  /* ---------- 最终呈现（上下翻转） ---------- */
  const FRAG_PRESENT = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uTex;
void main(){ o = texture(uTex, vUv); }`;

  /* ---------- 直接呈现到画布：RGB 取场景，A 取遮罩，同时翻转 Y ---------- */
  const FRAG_PRESENT_A = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uScene;
uniform sampler2D uMask;
uniform float uAlpha;
void main(){
  vec2 uv = vUv;   // 场景纹理本身就是图像顺序，不要再翻
  vec3 c = texture(uScene, uv).rgb;
  float m = texture(uMask, uv).a;
  o = vec4(c, uAlpha > 0.5 ? m : 1.0);
}`;

  /* ---------- 导出合成：RGB 取场景，A 取遮罩 ---------- */
  const FRAG_COMPOSE = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uScene;
uniform sampler2D uMask;
uniform float uAlphaMode;
void main(){
  vec4 s = texture(uScene, vUv);
  float m = texture(uMask, vUv).a;
  o = uAlphaMode > 0.5 ? vec4(s.rgb, m) : vec4(s.rgb, 1.0);
}`;

  /* ---------- 可分离高斯模糊 ---------- */
  const FRAG_BLUR = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uTex;
uniform vec2 uDir;      // 一步的 UV 偏移
void main(){
  vec4 c = texture(uTex, vUv) * 0.2042;
  c += (texture(uTex, vUv + uDir * 1.0) + texture(uTex, vUv - uDir * 1.0)) * 0.1802;
  c += (texture(uTex, vUv + uDir * 2.0) + texture(uTex, vUv - uDir * 2.0)) * 0.1238;
  c += (texture(uTex, vUv + uDir * 3.0) + texture(uTex, vUv - uDir * 3.0)) * 0.0663;
  c += (texture(uTex, vUv + uDir * 4.0) + texture(uTex, vUv - uDir * 4.0)) * 0.0276;
  o = c;
}`;

  /* ---------- 遮罩（仅卡片形状覆盖度） ---------- */
  const FRAG_MASK = `#version 300 es
precision highp float;
out vec4 o;
uniform vec2 uRes, uCenter, uHalf;
uniform float uRadius, uCorner, uShape, uRot;

float hash21(vec2 p){
  p = fract(p * vec2(123.34, 456.21));
  p += dot(p, p + 45.32);
  return fract(p.x * p.y);
}

float sdShape(vec2 p, vec2 b, float r, float n){
  // 圆角吃满短边（胶囊 / 最大圆角矩形）时改用真圆角，否则超椭圆指数会把两端拉成"方头"
  if (r > min(b.x, b.y) * 0.995) n = 2.0;
  vec2 q = abs(p) - b + r;
  float k = pow(pow(max(q.x,0.0), n) + pow(max(q.y,0.0), n), 1.0/n);
  return min(max(q.x,q.y),0.0) + k - r;
}

float sdEllipse(vec2 p, vec2 ab){
  float k1 = length(p / ab);
  float k2 = length(p / (ab * ab));
  if (k2 < 1e-6) return -min(ab.x, ab.y);
  return (k1 - 1.0) * k1 / k2;
}

float sdTriangle(vec2 p, vec2 p0, vec2 p1, vec2 p2){
  vec2 e0 = p1 - p0, e1 = p2 - p1, e2 = p0 - p2;
  vec2 v0 = p - p0, v1 = p - p1, v2 = p - p2;
  vec2 pq0 = v0 - e0 * clamp(dot(v0, e0) / dot(e0, e0), 0.0, 1.0);
  vec2 pq1 = v1 - e1 * clamp(dot(v1, e1) / dot(e1, e1), 0.0, 1.0);
  vec2 pq2 = v2 - e2 * clamp(dot(v2, e2) / dot(e2, e2), 0.0, 1.0);
  float s = sign(e0.x * e2.y - e0.y * e2.x);
  vec2 d = min(min(vec2(dot(pq0, pq0), s * (v0.x * e0.y - v0.y * e0.x)),
                   vec2(dot(pq1, pq1), s * (v1.x * e1.y - v1.y * e1.x))),
                   vec2(dot(pq2, pq2), s * (v2.x * e2.y - v2.y * e2.x)));
  return -sqrt(d.x) * sign(d.y);
}

float sdShapeEx(vec2 p, vec2 b, float r, float n, float shape){
  if (shape > 1.5) return sdTriangle(p, vec2(0.0, -b.y), vec2(-b.x, b.y), vec2(b.x, b.y));
  if (shape > 0.5) return sdEllipse(p, b);
  return sdShape(p, b, r, n);
}

void main(){
  vec2 p = vec2(gl_FragCoord.x, uRes.y - gl_FragCoord.y) - uCenter;
  /* 旋转：只转形状所在的局部坐标，背景采样仍在屏幕空间，折出来的才是"转过去的玻璃" */
  if (uRot != 0.0) { float c = cos(-uRot), s = sin(-uRot); p = vec2(p.x * c - p.y * s, p.x * s + p.y * c); }
  float sd = sdShapeEx(p, uHalf, uRadius, uCorner, uShape);
  o = vec4(0.0, 0.0, 0.0, smoothstep(0.75, -0.75, sd));
}`;

  /* ---------- 液态玻璃主体 ---------- */
  const FRAG_GLASS = `#version 300 es
precision highp float;
out vec4 o;

uniform vec2  uRes;
uniform vec2  uCenter;
uniform vec2  uHalf;
uniform float uRot;
uniform float uRadius;
uniform float uCorner;
uniform float uShape;
uniform float uBezel;
uniform float uThickness;
uniform float uIOR;
uniform float uBlur;
uniform float uEdgeBend;
uniform float uEdgeAngle;
uniform float uRefract;
uniform float uMag;
uniform float uDispersion;
uniform float uDispDepth;
uniform float uGlowWidth;
uniform float uGrainAngle;
uniform float uGrainScale;
uniform float uTint;
uniform vec3  uTintColor;
uniform float uSpec;
uniform float uShadow;
uniform float uShadowY;
uniform float uOpacity;
uniform float uInner;
uniform float uGrain;
uniform vec2  uLight;
uniform int   uBlurOn;

uniform sampler2D uSharp;
uniform sampler2D uBlurTex;

float hash21(vec2 p){
  p = fract(p * vec2(123.34, 456.21));
  p += dot(p, p + 45.32);
  return fract(p.x * p.y);
}

/* 有格子尺寸的值噪声：纹理要"看得出格子"才谈得上方向和粗细，
   逐像素白噪声导出成 JPEG 再缩放之后会被平均掉，等于没有。 */
float vnoise(vec2 p){
  vec2 i = floor(p), f = fract(p);
  f = f * f * (3.0 - 2.0 * f);
  float a = hash21(i);
  float b = hash21(i + vec2(1.0, 0.0));
  float c = hash21(i + vec2(0.0, 1.0));
  float d = hash21(i + vec2(1.0, 1.0));
  return mix(mix(a, b, f.x), mix(c, d, f.x), f.y);
}

float sdShape(vec2 p, vec2 b, float r, float n){
  if (r > min(b.x, b.y) * 0.995) n = 2.0;
  vec2 q = abs(p) - b + r;
  float k = pow(pow(max(q.x,0.0), n) + pow(max(q.y,0.0), n), 1.0/n);
  return min(max(q.x,q.y), 0.0) + k - r;
}

float sdEllipse(vec2 p, vec2 ab){
  float k1 = length(p / ab);
  float k2 = length(p / (ab * ab));
  if (k2 < 1e-6) return -min(ab.x, ab.y);
  return (k1 - 1.0) * k1 / k2;
}

float sdTriangle(vec2 p, vec2 p0, vec2 p1, vec2 p2){
  vec2 e0 = p1 - p0, e1 = p2 - p1, e2 = p0 - p2;
  vec2 v0 = p - p0, v1 = p - p1, v2 = p - p2;
  vec2 pq0 = v0 - e0 * clamp(dot(v0, e0) / dot(e0, e0), 0.0, 1.0);
  vec2 pq1 = v1 - e1 * clamp(dot(v1, e1) / dot(e1, e1), 0.0, 1.0);
  vec2 pq2 = v2 - e2 * clamp(dot(v2, e2) / dot(e2, e2), 0.0, 1.0);
  float s = sign(e0.x * e2.y - e0.y * e2.x);
  vec2 d = min(min(vec2(dot(pq0, pq0), s * (v0.x * e0.y - v0.y * e0.x)),
                   vec2(dot(pq1, pq1), s * (v1.x * e1.y - v1.y * e1.x))),
                   vec2(dot(pq2, pq2), s * (v2.x * e2.y - v2.y * e2.x)));
  return -sqrt(d.x) * sign(d.y);
}

float sdShapeEx(vec2 p, vec2 b, float r, float n, float shape){
  if (shape > 1.5) return sdTriangle(p, vec2(0.0, -b.y), vec2(-b.x, b.y), vec2(b.x, b.y));
  if (shape > 0.5) return sdEllipse(p, b);
  return sdShape(p, b, r, n);
}

/* 形状外法线。圆角矩形走解析梯度：有限差分在角上会把方向"卡"成 45°，
   整条 45° 线上的折射偏移方向相同，于是出现一道折痕（V 形亮线）。
   其它形状本身光滑，1px 差分足够。 */
vec2 gradShape(vec2 p, vec2 b, float r, float n, float shape){
  if (shape < 0.5) {
    vec2 q = abs(p) - b + r;
    vec2 s = vec2(p.x < 0.0 ? -1.0 : 1.0, p.y < 0.0 ? -1.0 : 1.0);
    if (q.x > 0.0 && q.y > 0.0) {
      if (abs(n - 2.0) < 0.01) return normalize(q) * s;
      vec2 gq = vec2(pow(q.x, n - 1.0), pow(q.y, n - 1.0));   // 超椭圆角：p-范数梯度
      float L = length(gq);
      return (L > 1e-6 ? gq / L : vec2(0.0, -1.0)) * s;
    }
    if (q.x > 0.0) return vec2(s.x, 0.0);
    if (q.y > 0.0) return vec2(0.0, s.y);
    return vec2(0.0, -1.0);
  }
  float eps = 1.0;
  float sd0 = sdShapeEx(p, b, r, n, shape);
  vec2 g = vec2(sdShapeEx(p + vec2(eps, 0.0), b, r, n, shape) - sd0,
                sdShapeEx(p + vec2(0.0, eps), b, r, n, shape) - sd0);
  float L = length(g);
  return L > 1e-5 ? g / L : vec2(0.0, -1.0);
}

void main(){
  vec2 fragPx = vec2(gl_FragCoord.x, uRes.y - gl_FragCoord.y);
  vec2 p = fragPx - uCenter;
  /* 旋转：形状在局部坐标里算，背景仍在屏幕空间采样 —— 玻璃转过去时，
     折进来看的必须是它新位置下面的画面，不能把背景跟着一起转。 */
  float cr = cos(uRot), sr = sin(uRot);
  vec2 pScr = p;
  if (uRot != 0.0) p = vec2(p.x * cr + p.y * sr, -p.x * sr + p.y * cr);
  float sd = sdShapeEx(p, uHalf, uRadius, uCorner, uShape);

  /* ---------- 外侧：柔和投影 ---------- */
  if (sd > 0.0) {
    float sdd = sdShapeEx(p - vec2(0.0, uShadowY), uHalf, uRadius, uCorner, uShape);
    float d = max(sdd, 0.0);
    /* 两层：贴边接触阴影 + 远场柔和投影，玻璃才"落"在画面上 */
    float tight = exp(-(d * d) / (2.0 * 6.0 * 6.0));
    float soft  = exp(-(d * d) / (2.0 * 14.0 * 14.0));
    float a = uShadow * (soft * 0.45 + tight * 0.42);
    /* 贴图边界淡出：图片只比玻璃大几个像素，硬切会留下一条直线 */
    a *= smoothstep(0.0, 24.0, min(min(fragPx.x, uRes.x - fragPx.x), min(fragPx.y, uRes.y - fragPx.y)));
    if (a < 0.002) discard;
    o = vec4(0.012, 0.016, 0.035, a);
    return;
  }

  float dist = -sd;
  /* 倒角带宽最多吃到短边的 55%：再大就会把胶囊两端、圆角矩形的圆角整个吞掉，
     看起来像"形状变了"。超出部分夹住，只让折射更强，不动轮廓。 */
  float bezelCap = min(uHalf.x, uHalf.y) * 0.55;
  float bezel = clamp(uBezel, 1.0, max(bezelCap, 1.0));
  float t = clamp(dist / bezel, 0.0, 1.0);

  /* 形状外法线（圆角矩形解析求解，角上连续） */
  vec2 grad = gradShape(p, uHalf, uRadius, uCorner, uShape);
  /* 法线在局部坐标里算出来，光照和折射偏移都要回到屏幕坐标才跟得上真实光向 */
  vec2 gScr = grad;
  if (uRot != 0.0) gScr = vec2(grad.x * cr - grad.y * sr, grad.x * sr + grad.y * cr);

  /* band: 1 在轮廓线上 → 0 在倒角内侧 */
  float band = 1.0 - smoothstep(0.0, 1.0, t);
  /* 折射率参与弯折强度：1.52 为基准（与以前完全一致），越密折得越狠 */
  float thicknessK = uThickness / 40.0 * clamp((uIOR - 1.0) / 0.52, 0.25, 2.2);

  /* ---------- 曲面折射：坡面比倒角更宽，形成明显的透镜弯折带 ---------- */
  /* 折射带宽度不能超过圆角半径：偏移曲线会在角上自交，出现折痕 */
  float bandW = bezel * 1.55;
  if (uRadius > 1.0) bandW = min(bandW, uRadius * 0.95);
  float ur = clamp(dist / bandW, 0.0, 1.0);
  float slope = pow(1.0 - ur, uEdgeAngle);
  float bendPx = slope * bezel * uEdgeBend * 1.9 * thicknessK * uRefract;
  /* 折射偏移也有上限，否则会去采样画面外，边缘出现竖向条纹、看着像被压成了矩形 */
  bendPx = min(bendPx, min(uHalf.x, uHalf.y) * 0.6);
  vec2 offPx = -gScr * bendPx - pScr * (uMag * thicknessK);

  vec2 glPx = gl_FragCoord.xy;
  vec2 offUv = vec2(offPx.x, -offPx.y) / uRes;   // y-down 像素 → GL 的 v 方向
  vec2 baseUv = glPx / uRes;

  /* ---------- 彩虹色散：沿法线方向的横向分裂 ----------
     以前是给折射偏移乘 (1±disp)，偏移本身在中心区域接近 0，乘完还是 0，
     所以改了看不出变化。改成独立的像素偏移，强度只跟色散值和厚度有关。
     "色散范围"控制它从轮廓往里延伸多深：0 = 只贴边一圈，1 = 整个倒角带 */
  /* "色散范围"直接给彩色边的像素宽度，而不是占倒角带的百分比：
     倒角带一窄（默认 bezel=10 只有 15px），0.45 和 1.0 都挤在十几像素里，看着一模一样。 */
  float depth = clamp(uDispDepth, 0.0, 1.0);
  float reachPx = mix(6.0, max(bandW * 3.4, 12.0), depth);
  /* 范围越大，红蓝分离也越大：只放宽"作用区域"而不加分离量的话，
     分离量只有几个像素，范围从 28px 拉到 52px 看起来还是一样的。 */
  float splitPx = min(uDispersion * (7.0 + 15.0 * depth) * thicknessK, min(uHalf.x, uHalf.y) * 0.45);
  float dispPx = splitPx * (1.0 - smoothstep(reachPx * 0.30, reachPx, dist));
  vec2 dOffUv = -gScr * dispPx / uRes;
  vec3 col;

  if (uBlurOn == 1) {
    col.r = texture(uBlurTex, baseUv + offUv + dOffUv).r;
    col.g = texture(uBlurTex, baseUv + offUv).g;
    col.b = texture(uBlurTex, baseUv + offUv - dOffUv).b;
    /* 边缘透镜带：这一圈几乎不模糊，只被强烈弯折 —— 玻璃厚度感的来源 */
    vec3 sharp = texture(uSharp, baseUv + offUv * 1.55).rgb;
    float lensBand = pow(1.0 - clamp(dist / (bezel * 1.35), 0.0, 1.0), 0.9);
    col = mix(col, sharp, clamp(lensBand, 0.0, 1.0) * 0.9);
  } else {
    col.r = texture(uSharp, baseUv + offUv + dOffUv).r;
    col.g = texture(uSharp, baseUv + offUv).g;
    col.b = texture(uSharp, baseUv + offUv - dOffUv).b;
  }

  /* ---------- 材质：提饱和而不是漂白 ---------- */
  float lum = dot(col, vec3(0.2126, 0.7152, 0.0722));
  col = mix(vec3(lum), col, 1.32);
  col = col * 1.015 + 0.004;
  col = mix(col, uTintColor * (0.40 + 0.95 * lum), uTint);

  /* 底部内阴影（厚度） */
  float innerDark = band * (0.30 + 0.70 * clamp(gScr.y, 0.0, 1.0));
  col *= 1.0 - uInner * 0.26 * innerDark;

  /* ---------- 边缘光：有方向的"管状"高光 ---------- */
  float ndl  = dot(gScr, uLight);
  float litS = pow(clamp(ndl, 0.0, 1.0), 1.35);
  float litD = pow(clamp(-ndl, 0.0, 1.0), 1.8);
  float fres = pow(band, uGlowWidth);

  col += vec3(fres * uSpec * (0.03 + 0.62 * litS));
  col *= 1.0 - 0.20 * fres * litD;                 // 背光侧压暗，边缘才立起来

  /* 轮廓线：只亮受光那一侧 */
  float line = 1.0 - smoothstep(0.0, 1.15, dist);
  col += vec3(line * uSpec * (0.06 + 0.70 * litS));

  /* 顶部内侧细亮线：玻璃"壁厚"的收口 */
  float topRim = (1.0 - smoothstep(0.0, 2.6, dist)) * clamp(-gScr.y, 0.0, 1.0);
  col += vec3(topRim * uSpec * 0.22);

  /* 表面纹理：真实玻璃不是纯色平面。
     以前是逐像素白噪声、振幅只有 ±2.5%，导出成 JPEG 再缩放就被平均掉了，
     所以"纹理强度/方向/粗细"三个参数怎么调都看不出变化。
     现在是有格子尺寸的值噪声、沿一个方向拉长：方向转一下、粗细拉一下都看得见。 */
  float ca = cos(uGrainAngle), sa = sin(uGrainAngle);
  vec2 rp = mat2(ca, -sa, sa, ca) * p;                  // 转到纹理坐标系
  float gs = max(uGrainScale, 0.2);
  vec2 gp = vec2(rp.x * 0.140, rp.y * 0.075) / gs;      // 沿 x 拉长的细纹；gs 越大越粗
  float g = vnoise(gp) * 0.62 + vnoise(gp * 2.35 + 7.3) * 0.38 - 0.5;
  col += g * 0.15 * uGrain;

  float alpha = (1.0 - smoothstep(-0.6, 0.9, sd)) * uOpacity;
  o = vec4(col, alpha);
}`;

  function compile(gl, type, src) {
    const s = gl.createShader(type);
    gl.shaderSource(s, src);
    gl.compileShader(s);
    if (!gl.getShaderParameter(s, gl.COMPILE_STATUS)) {
      const log = gl.getShaderInfoLog(s);
      console.error(log, src.split('\n').map((l, i) => (i + 1) + ': ' + l).join('\n'));
      throw new Error('Shader compile failed: ' + log);
    }
    return s;
  }

  function program(gl, vs, fs) {
    const p = gl.createProgram();
    gl.attachShader(p, compile(gl, gl.VERTEX_SHADER, vs));
    gl.attachShader(p, compile(gl, gl.FRAGMENT_SHADER, fs));
    gl.linkProgram(p);
    if (!gl.getProgramParameter(p, gl.LINK_STATUS)) throw new Error('Link failed: ' + gl.getProgramInfoLog(p));
    return p;
  }

  class LiquidGlass {
    constructor(canvas) {
      this.canvas = canvas;
      this.gl = canvas.getContext('webgl2', {
        alpha: true, premultipliedAlpha: false, antialias: false,
        preserveDrawingBuffer: true, powerPreference: 'high-performance'
      });
      if (!this.gl) throw new Error('需要 WebGL2 支持');
      this.gl_ = this.gl;
      this.width = 1920; this.height = 1080;
      this.cards = [];
      this.background = { type: 'gradient', css: '#1b1e2b' };
      this.bgCanvas = document.createElement('canvas');
      this.bg2d = this.bgCanvas.getContext('2d', { willReadFrequently: false });
      this.bgDirty = true;
      this._initGL();
    }

    _initGL() {
      const gl = this.gl_;
      this.progBg = program(gl, VERT, FRAG_BG);
      this.progPresent = program(gl, VERT, FRAG_PRESENT);
      this.progPresentA = program(gl, VERT, FRAG_PRESENT_A);
      this.progCompose = program(gl, VERT, FRAG_COMPOSE);
      this.progBlur = program(gl, VERT, FRAG_BLUR);
      this.progMask = program(gl, VERT, FRAG_MASK);
      this.progGlass = program(gl, VERT, FRAG_GLASS);

      const quad = new Float32Array([-1, -1, 3, -1, -1, 3]); // 覆盖出屏三角形
      this.vao = gl.createVertexArray();
      gl.bindVertexArray(this.vao);
      const buf = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, buf);
      gl.bufferData(gl.ARRAY_BUFFER, quad, gl.STATIC_DRAW);
      gl.enableVertexAttribArray(0);
      gl.vertexAttribPointer(0, 2, gl.FLOAT, false, 0, 0);
      gl.bindVertexArray(null);

      this.bgTex = this._tex();
      gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, 1, 1, 0, gl.RGBA, gl.UNSIGNED_BYTE, new Uint8Array([30, 32, 44, 255]));
    }

    _tex() {
      const gl = this.gl_;
      const t = gl.createTexture();
      gl.bindTexture(gl.TEXTURE_2D, t);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MIN_FILTER, gl.LINEAR);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_MAG_FILTER, gl.LINEAR);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_S, gl.CLAMP_TO_EDGE);
      gl.texParameteri(gl.TEXTURE_2D, gl.TEXTURE_WRAP_T, gl.CLAMP_TO_EDGE);
      return t;
    }

    _fbo(w, h) {
      const gl = this.gl_;
      const tex = this._tex();
      gl.bindTexture(gl.TEXTURE_2D, tex);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA8, w, h, 0, gl.RGBA, gl.UNSIGNED_BYTE, null);
      const fbo = gl.createFramebuffer();
      gl.bindFramebuffer(gl.FRAMEBUFFER, fbo);
      gl.framebufferTexture2D(gl.FRAMEBUFFER, gl.COLOR_ATTACHMENT0, gl.TEXTURE_2D, tex, 0);
      gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      return { fbo, tex, w, h };
    }

    configure(w, h) {
      const gl = this.gl_;
      if (this._cw === w && this._ch === h && this.fbScene) {
        this.width = w; this.height = h; this.bgDirty = true;
        return;
      }
      this._cw = w; this._ch = h;
      this.width = w; this.height = h;
      if (this.canvas.width !== w) this.canvas.width = w;
      if (this.canvas.height !== h) this.canvas.height = h;
      [this.fbScene, this.fbSnap, this.fbMask, this.fbExp, this.fbBlurA, this.fbBlurB]
        .forEach(f => { if (f) { gl.deleteFramebuffer(f.fbo); gl.deleteTexture(f.tex); } });
      this.fbScene = this._fbo(w, h);
      this.fbSnap = this._fbo(w, h);
      this.fbMask = this._fbo(w, h);
      this.fbExp = this._fbo(w, h);
      const hw = Math.max(2, Math.round(w / 2)), hh = Math.max(2, Math.round(h / 2));
      this.fbBlurA = this._fbo(hw, hh);
      this.fbBlurB = this._fbo(hw, hh);
      this.bgCanvas.width = w; this.bgCanvas.height = h;
      this.bgDirty = true;
    }

    setBackground(bg) {
      if (bg && !bg.type) bg.type = bg.layers ? 'layers' : (bg.el ? 'image' : 'color');
      this.background = bg; this.bgDirty = true;
    }
    setCards(cards) { this.cards = cards; }

    /* 把背景绘制到 2D 画布（cover 填充） */
    _paintBackground() {
      const c = this.bg2d, W = this.width, H = this.height;
      const bg = this.background;
      if (bg.type !== 'video') this.bgDirty = false;
      c.setTransform(1, 0, 0, 1, 0, 0);
      c.globalAlpha = 1;
      c.clearRect(0, 0, W, H);
      if (bg.type === 'color') {
        c.fillStyle = bg.color || '#000'; c.fillRect(0, 0, W, H);
      } else if (bg.type === 'layers') {
        c.fillStyle = bg.base || '#0b1020';
        c.fillRect(0, 0, W, H);
        for (const L of bg.layers || []) {
          let g;
          if (L.type === 'radial') {
            g = c.createRadialGradient(L.cx * W, L.cy * H, 0, L.cx * W, L.cy * H, L.r * Math.max(W, H));
          } else {
            g = c.createLinearGradient(L.x0 * W, L.y0 * H, L.x1 * W, L.y1 * H);
          }
          for (const [p, col] of L.stops) g.addColorStop(p, col);
          c.fillStyle = g;
          c.fillRect(0, 0, W, H);
        }
        if (bg.grain) {
          c.save(); c.globalAlpha = bg.grain;
          for (let i = 0; i < 9000; i++) {
            c.fillStyle = Math.random() > 0.5 ? '#fff' : '#000';
            c.fillRect(Math.random() * W, Math.random() * H, 1.2, 1.2);
          }
          c.restore();
        }
      } else if (bg.type === 'image' || bg.type === 'video') {
        const src = bg.el;
        const sw = src.videoWidth || src.naturalWidth || src.width;
        const sh = src.videoHeight || src.naturalHeight || src.height;
        if (sw && sh) {
          const s = Math.max(W / sw, H / sh);
          const dw = sw * s, dh = sh * s;
          c.drawImage(src, (W - dw) / 2, (H - dh) / 2, dw, dh);
        }
      }
      const gl = this.gl_;
      gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
      gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, this.bgCanvas);
    }

    _fullscreen() {
      const gl = this.gl_;
      gl.bindVertexArray(this.vao);
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    }

    _blurBackdrop(radius) {
      const gl = this.gl_;
      const hw = this.fbBlurA.w, hh = this.fbBlurA.h;
      // 下采样：半分辨率取样点正好落在 4 个整像素的交界上，双线性=2×2 平均，不会出锯齿
      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbBlurA.fbo);
      gl.viewport(0, 0, hw, hh);
      gl.useProgram(this.progBg);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbSnap.tex);
      gl.uniform1i(gl.getUniformLocation(this.progBg, 'uTex'), 0);
      this._fullscreen();

      // 可分离高斯：9 抽头 × 2~3 遍。多遍串联等效于一个更纯的高斯核；
      // 单遍在大半径下步长太稀，会露出方块感（像马赛克），两遍以上才干净。
      const passes = radius >= 26 ? 3 : 2;
      const step = Math.max(radius * 0.5 / 4.0, 0.8) / Math.sqrt(passes) / hw;

      gl.useProgram(this.progBlur);
      const uTex = gl.getUniformLocation(this.progBlur, 'uTex');
      const uDir = gl.getUniformLocation(this.progBlur, 'uDir');
      gl.uniform1i(uTex, 0);

      const A = this.fbBlurA, B = this.fbBlurB;
      for (let i = 0; i < passes; i++) {
        // 水平 A→B
        gl.bindFramebuffer(gl.FRAMEBUFFER, B.fbo);
        gl.viewport(0, 0, hw, hh);
        gl.bindTexture(gl.TEXTURE_2D, A.tex);
        gl.uniform2f(uDir, step, 0);
        this._fullscreen();
        // 垂直 B→A（最后一定落回 A，玻璃着色器就取 A）
        gl.bindFramebuffer(gl.FRAMEBUFFER, A.fbo);
        gl.viewport(0, 0, hw, hh);
        gl.bindTexture(gl.TEXTURE_2D, B.tex);
        gl.uniform2f(uDir, 0, step * (hw / hh));
        this._fullscreen();
      }
    }

    render(timeMs) {
      const gl = this.gl_;
      if (this.bgDirty || this.background.type === 'video') this._paintBackground();

      gl.disable(gl.DEPTH_TEST);
      gl.disable(gl.CULL_FACE);

      // 1. 背景
      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbScene.fbo);
      gl.viewport(0, 0, this.width, this.height);
      gl.disable(gl.BLEND);
      gl.useProgram(this.progBg);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
      gl.uniform1i(gl.getUniformLocation(this.progBg, 'uTex'), 0);
      this._fullscreen();

      // 2. 逐卡片合成
      gl.enable(gl.BLEND);
      gl.blendFuncSeparate(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA, gl.ONE, gl.ONE_MINUS_SRC_ALPHA);

      for (const card of this.cards) {
        if (card.visible === false) continue;
        // 快照当前场景
        gl.bindFramebuffer(gl.READ_FRAMEBUFFER, this.fbScene.fbo);
        gl.bindFramebuffer(gl.DRAW_FRAMEBUFFER, this.fbSnap.fbo);
        gl.blitFramebuffer(0, 0, this.width, this.height, 0, 0, this.width, this.height, gl.COLOR_BUFFER_BIT, gl.NEAREST);
        gl.bindFramebuffer(gl.READ_FRAMEBUFFER, null);
        gl.bindFramebuffer(gl.DRAW_FRAMEBUFFER, null);

        if (card.blur > 0.4) this._blurBackdrop(card.blur);

        gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbScene.fbo);
        gl.viewport(0, 0, this.width, this.height);

        // 只绘制卡片附近区域
        let pad = Math.max(card.blur + 90, 120);
        if (card.rot) pad += (Math.hypot(card.w, card.h) - Math.min(card.w, card.h)) / 2;
        const x0 = Math.max(0, Math.floor(card.x - card.w / 2 - pad));
        const y0 = Math.max(0, Math.floor(card.y - card.h / 2 - pad));
        const x1 = Math.min(this.width, Math.ceil(card.x + card.w / 2 + pad));
        const y1 = Math.min(this.height, Math.ceil(card.y + card.h / 2 + pad));
        gl.enable(gl.SCISSOR_TEST);
        gl.scissor(x0, this.height - y1, x1 - x0, y1 - y0);

        const P = this.progGlass;
        gl.useProgram(P);
        const U = n => gl.getUniformLocation(P, n);
        gl.uniform2f(U('uRes'), this.width, this.height);
        gl.uniform2f(U('uCenter'), card.x, card.y);
        gl.uniform2f(U('uHalf'), card.w / 2, card.h / 2);
        gl.uniform1f(U('uRot'), card.rot || 0);
        gl.uniform1f(U('uRadius'), Math.min(card.r, Math.min(card.w, card.h) / 2));
        gl.uniform1f(U('uCorner'), card.corner ?? 4.0);
        gl.uniform1f(U('uShape'), card.shape != null ? card.shape : (card.ellipse ? 1.0 : 0.0));
        gl.uniform1f(U('uBezel'), card.bezel ?? 18);
        gl.uniform1f(U('uThickness'), card.thickness ?? 40);
        gl.uniform1f(U('uIOR'), card.ior ?? 1.5);
        gl.uniform1f(U('uBlur'), card.blur ?? 18);
        gl.uniform1f(U('uEdgeBend'), card.edgeBend ?? 0.85);
        gl.uniform1f(U('uEdgeAngle'), card.edgeAngle ?? 1.15);
        gl.uniform1f(U('uRefract'), card.refract ?? 1.0);
        gl.uniform1f(U('uMag'), card.mag ?? 0.013);
        gl.uniform1f(U('uDispDepth'), card.dispDepth ?? 0.0);
        gl.uniform1f(U('uGlowWidth'), card.glowWidth ?? 3.2);
        gl.uniform1f(U('uGrainAngle'), card.grainAngle ?? 0.0);
        gl.uniform1f(U('uGrainScale'), card.grainScale ?? 1.31);
        gl.uniform1f(U('uDispersion'), card.dispersion ?? 0.35);
        gl.uniform1f(U('uTint'), card.tint ?? 0.12);
        gl.uniform3f(U('uTintColor'), ...(card.tintColor || [1, 1, 1]));
        gl.uniform1f(U('uSpec'), card.spec ?? 0.85);
        gl.uniform1f(U('uShadow'), card.shadow ?? 0.5);
        gl.uniform1f(U('uShadowY'), card.shadowY ?? 14);
        gl.uniform1f(U('uOpacity'), card.opacity ?? 1);
        gl.uniform1f(U('uInner'), card.inner ?? 0.5);
        gl.uniform1f(U('uGrain'), card.grain ?? 0.55);
        const L = card.light || [-0.55, -0.83];
        const ln = Math.hypot(L[0], L[1]) || 1;
        gl.uniform2f(U('uLight'), L[0] / ln, L[1] / ln);
        gl.uniform1i(U('uBlurOn'), card.blur > 0.4 ? 1 : 0);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, this.fbSnap.tex);
        gl.uniform1i(U('uSharp'), 0);
        gl.activeTexture(gl.TEXTURE1);
        gl.bindTexture(gl.TEXTURE_2D, this.fbBlurA.tex);
        gl.uniform1i(U('uBlurTex'), 1);
        this._fullscreen();
        gl.disable(gl.SCISSOR_TEST);
      }

      // 3. 呈现
      gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      gl.viewport(0, 0, this.width, this.height);
      gl.disable(gl.BLEND);
      gl.clearColor(0, 0, 0, 0);
      gl.clear(gl.COLOR_BUFFER_BIT);
      gl.useProgram(this.progPresent);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      gl.uniform1i(gl.getUniformLocation(this.progPresent, 'uTex'), 0);
      this._fullscreen();
    }

    /* 直接画到画布（透明底），省掉 readPixels → putImageData 的往返 */
    present({ alpha = false } = {}) {
      const gl = this.gl_;
      const W = this.width, H = this.height;

      if (alpha) {
        gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbMask.fbo);
        gl.viewport(0, 0, W, H);
        gl.clearColor(0, 0, 0, 0);
        gl.clear(gl.COLOR_BUFFER_BIT);
        gl.enable(gl.BLEND);
        gl.blendEquation(gl.FUNC_ADD);
        gl.blendFunc(gl.ONE, gl.ONE);
        gl.useProgram(this.progMask);
        const M = this.progMask, MU = n => gl.getUniformLocation(M, n);
        gl.uniform2f(MU('uRes'), W, H);
        for (const card of this.cards) {
          if (card.visible === false) continue;
          gl.uniform2f(MU('uCenter'), card.x, card.y);
          gl.uniform2f(MU('uHalf'), card.w / 2, card.h / 2);
          gl.uniform1f(MU('uRot'), card.rot || 0);
          gl.uniform1f(MU('uRadius'), Math.min(card.r, Math.min(card.w, card.h) / 2));
          gl.uniform1f(MU('uCorner'), card.corner ?? 4.0);
          gl.uniform1f(MU('uShape'), card.shape != null ? card.shape : (card.ellipse ? 1.0 : 0.0));
          this._fullscreen();
        }
        gl.disable(gl.BLEND);
      }

      gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      gl.viewport(0, 0, W, H);
      gl.disable(gl.BLEND);
      gl.clearColor(0, 0, 0, 0);
      gl.clear(gl.COLOR_BUFFER_BIT);
      const P = this.progPresentA;
      gl.useProgram(P);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      gl.uniform1i(gl.getUniformLocation(P, 'uScene'), 0);
      gl.activeTexture(gl.TEXTURE1);
      gl.bindTexture(gl.TEXTURE_2D, this.fbMask.tex);
      gl.uniform1i(gl.getUniformLocation(P, 'uMask'), 1);
      gl.uniform1f(gl.getUniformLocation(P, 'uAlpha'), alpha ? 1 : 0);
      this._fullscreen();
    }

    /* 导出：alpha=true 时输出透明背景（RGB 仍带折射后的背景色） */
    capture({ alpha = false, scale = 1 } = {}) {
      const gl = this.gl_;
      const W = this.width, H = this.height;

      if (alpha) {
        // 遮罩通道
        gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbMask.fbo);
        gl.viewport(0, 0, W, H);
        gl.clearColor(0, 0, 0, 0);
        gl.clear(gl.COLOR_BUFFER_BIT);
        gl.enable(gl.BLEND);
        gl.blendEquation(gl.FUNC_ADD);
        gl.blendFunc(gl.ONE, gl.ONE);   // 多张卡片的覆盖度累加，避免互相清零
        gl.useProgram(this.progMask);
        const M = this.progMask, MU = n => gl.getUniformLocation(M, n);
        gl.uniform2f(MU('uRes'), W, H);
        for (const card of this.cards) {
          if (card.visible === false) continue;
          gl.uniform2f(MU('uCenter'), card.x, card.y);
          gl.uniform2f(MU('uHalf'), card.w / 2, card.h / 2);
          gl.uniform1f(MU('uRot'), card.rot || 0);
          gl.uniform1f(MU('uRadius'), Math.min(card.r, Math.min(card.w, card.h) / 2));
          gl.uniform1f(MU('uCorner'), card.corner ?? 4.0);
          gl.uniform1f(MU('uShape'), card.shape != null ? card.shape : (card.ellipse ? 1.0 : 0.0));
          this._fullscreen();
        }
        gl.disable(gl.BLEND);
        gl.blendEquation(gl.FUNC_ADD);
      }

      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbExp.fbo);
      gl.viewport(0, 0, W, H);
      gl.useProgram(this.progCompose);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      gl.uniform1i(gl.getUniformLocation(this.progCompose, 'uScene'), 0);
      gl.activeTexture(gl.TEXTURE1);
      gl.bindTexture(gl.TEXTURE_2D, this.fbMask.tex);
      gl.uniform1i(gl.getUniformLocation(this.progCompose, 'uMask'), 1);
      gl.uniform1f(gl.getUniformLocation(this.progCompose, 'uAlphaMode'), alpha ? 1 : 0);
      this._fullscreen();

      const px = new Uint8Array(W * H * 4);
      gl.readPixels(0, 0, W, H, gl.RGBA, gl.UNSIGNED_BYTE, px);
      gl.bindFramebuffer(gl.FRAMEBUFFER, null);

      // GL 原点在左下，翻转成图片顺序
      const out = document.createElement('canvas');
      out.width = W; out.height = H;
      const ctx = out.getContext('2d');
      const img = ctx.createImageData(W, H);
      const row = W * 4;
      for (let y = 0; y < H; y++) {
        img.data.set(px.subarray((H - 1 - y) * row, (H - y) * row), y * row);
      }
      ctx.putImageData(img, 0, 0);
      return out;
    }
  }

  global.LiquidGlass = LiquidGlass;
})(window);
