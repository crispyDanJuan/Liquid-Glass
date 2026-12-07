/* ============================================================
 * Liquid Glass Renderer — WebGL2, 零依赖
 * iOS 26 风格液态玻璃：曲面折射 / 色散 / 背景模糊 / 边缘高光
 * 高性能优化版：5-tap 双线性高斯 + 1/4 金字塔 + 模糊缓存 + 内核快路径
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

  /* ---------- 最终呈现 ---------- */
  const FRAG_PRESENT = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uTex;
void main(){ o = texture(uTex, vUv); }`;

  /* ---------- 直接呈现到画布：RGB 取场景/纯阴影，A 取主体+阴影遮罩 ---------- */
  const FRAG_PRESENT_A = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uScene;
uniform sampler2D uMask;
uniform float uAlpha;
void main(){
  vec3 c = texture(uScene, vUv).rgb;
  if (uAlpha <= 0.5) { o = vec4(c, 1.0); return; }
  vec4 m = texture(uMask, vUv);
  float bodyA = m.r;
  float shadA = m.g;
  float outA = bodyA + shadA * (1.0 - bodyA);
  if (outA < 0.001) { o = vec4(0.0); return; }
  vec3 shadCol = vec3(0.012, 0.016, 0.035);
  vec3 rgb = (bodyA >= 0.999) ? c : ((bodyA <= 0.001) ? shadCol : (c * bodyA + shadCol * shadA * (1.0 - bodyA)) / outA);
  o = vec4(rgb, outA);
}`;

  /* ---------- 导出合成：RGB 取场景/纯阴影，A 取遮罩 ---------- */
  const FRAG_COMPOSE = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uScene;
uniform sampler2D uMask;
uniform float uAlphaMode;
void main(){
  vec3 c = texture(uScene, vUv).rgb;
  if (uAlphaMode <= 0.5) { o = vec4(c, 1.0); return; }
  vec4 m = texture(uMask, vUv);
  float bodyA = m.r;
  float shadA = m.g;
  float outA = bodyA + shadA * (1.0 - bodyA);
  if (outA < 0.001) { o = vec4(0.0); return; }
  vec3 shadCol = vec3(0.012, 0.016, 0.035);
  vec3 rgb = (bodyA >= 0.999) ? c : ((bodyA <= 0.001) ? shadCol : (c * bodyA + shadCol * shadA * (1.0 - bodyA)) / outA);
  o = vec4(rgb, outA);
}`;

  /* ---------- 可分离高斯模糊（5 抽头双线性，数学精确等价于 9 抽头高斯） ---------- */
  const FRAG_BLUR = `#version 300 es
precision highp float;
in vec2 vUv; out vec4 o;
uniform sampler2D uTex;
uniform vec2 uDir;
void main(){
  vec4 c = texture(uTex, vUv) * 0.2042;
  c += (texture(uTex, vUv + uDir * 1.4072368) + texture(uTex, vUv - uDir * 1.4072368)) * 0.3040;
  c += (texture(uTex, vUv + uDir * 3.2939297) + texture(uTex, vUv - uDir * 3.2939297)) * 0.0939;
  o = c;
}`;

  /* ---------- 公共 SDF（零 pow 快路径：内侧直接返回、n=2/n=4 解析展开） ---------- */
  const SDF_COMMON = `
float sdShape(vec2 p, vec2 b, float r, float n){
  if (r > min(b.x, b.y) * 0.995) n = 2.0;
  vec2 q = abs(p) - b + r;
  if (q.x <= 0.0 && q.y <= 0.0) return max(q.x, q.y) - r;
  vec2 mq = max(q, 0.0);
  if (abs(n - 2.0) < 0.01) {
    return min(max(q.x, q.y), 0.0) + length(mq) - r;
  }
  float k;
  float gradLen = 1.0;
  if (abs(n - 4.0) < 0.01) {
    vec2 q2 = mq * mq;
    vec2 q4 = q2 * q2;
    k = sqrt(sqrt(q4.x + q4.y));
    if (mq.x > 1e-5 && mq.y > 1e-5 && k > 1e-5) {
      float g6 = q4.x * q2.x + q4.y * q2.y;
      gradLen = clamp(sqrt(g6) / (k * k * k), 0.80, 1.0);
    }
  } else {
    float ne = max(n, 1.01);
    float px = mq.x > 0.0 ? pow(mq.x, ne) : 0.0;
    float py = mq.y > 0.0 ? pow(mq.y, ne) : 0.0;
    float s = px + py;
    k = s > 0.0 ? pow(s, 1.0 / ne) : 0.0;
    if (mq.x > 1e-5 && mq.y > 1e-5 && k > 1e-5) {
      float gx = pow(mq.x / k, ne - 1.0);
      float gy = pow(mq.y / k, ne - 1.0);
      gradLen = clamp(sqrt(gx * gx + gy * gy), 0.75, 1.0);
    }
  }
  float rawD = min(max(q.x, q.y), 0.0) + k - r;
  return (q.x > 0.0 && q.y > 0.0) ? (rawD / gradLen) : rawD;
}

float sdEllipse(vec2 p, vec2 ab){
  vec2 a = max(ab, vec2(1e-4));
  float k1 = length(p / a);
  float k2 = length(p / (a * a));
  if (k2 < 1e-6) return -min(a.x, a.y);
  return (k1 - 1.0) * k1 / k2;
}

float sdTriangle(vec2 p, vec2 p0, vec2 p1, vec2 p2){
  vec2 e0 = p1 - p0, e1 = p2 - p1, e2 = p0 - p2;
  vec2 v0 = p - p0, v1 = p - p1, v2 = p - p2;
  vec2 pq0 = v0 - e0 * clamp(dot(v0, e0) / max(dot(e0, e0), 1e-6), 0.0, 1.0);
  vec2 pq1 = v1 - e1 * clamp(dot(v1, e1) / max(dot(e1, e1), 1e-6), 0.0, 1.0);
  vec2 pq2 = v2 - e2 * clamp(dot(v2, e2) / max(dot(e2, e2), 1e-6), 0.0, 1.0);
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
`;

  /* ---------- 遮罩：R=卡片主体覆盖度，G=外投影覆盖度，A=合成覆盖度 ---------- */
  const FRAG_MASK = `#version 300 es
precision highp float;
out vec4 o;
uniform vec2 uRes, uCenter, uHalf, uRotCS;
uniform float uRadius, uCorner, uShape, uOpacity, uShadow, uShadowY;
${SDF_COMMON}
vec3 applyGlassTint(vec3 col, float lum, vec3 tc, float tint) {
  vec3 wCol = mix(col, tc * (0.40 + 0.95 * lum), tint);
  float tMax = max(tc.r, max(tc.g, tc.b));
  float tMin = min(tc.r, min(tc.g, tc.b));
  float colored = clamp(((tMax - tMin) + (1.0 - tMax)) * 1.4, 0.0, 1.0);
  if (colored <= 0.001 || tint <= 0.001) return wCol;
  vec3 trans = col * mix(vec3(1.0), tc, clamp(tint * 1.15, 0.0, 1.0) * 0.92);
  vec3 body = tc * (0.35 + 0.55 * lum);
  vec3 cCol = mix(trans, body, clamp(tint * 0.72, 0.0, 1.0) * 0.85);
  return mix(wCol, cCol, colored);
}

void main(){
  vec2 fragPx = vec2(gl_FragCoord.x, uRes.y - gl_FragCoord.y);
  vec2 p = fragPx - uCenter;
  if (uRotCS.y != 0.0) { p = vec2(p.x * uRotCS.x + p.y * uRotCS.y, -p.x * uRotCS.y + p.y * uRotCS.x); }
  float sd = sdShapeEx(p, uHalf, uRadius, uCorner, uShape);
  float bodyA = smoothstep(0.75, -0.75, sd) * uOpacity;
  float shadA = 0.0;
  if (bodyA < 0.999 && uShadow > 0.002 && sd < 48.0 + abs(uShadowY)) {
    float sdd = sdShapeEx(p - vec2(0.0, uShadowY), uHalf, uRadius, uCorner, uShape);
    float d = max(sdd, 0.0);
    float tight = exp(-(d * d) * (1.0 / 72.0));
    float soft  = exp(-(d * d) * (1.0 / 392.0));
    shadA = uShadow * (soft * 0.45 + tight * 0.42);
    shadA *= smoothstep(0.0, 24.0, min(min(fragPx.x, uRes.x - fragPx.x), min(fragPx.y, uRes.y - fragPx.y)));
    if (shadA < 0.002) shadA = 0.0;
  }
  float outA = bodyA + shadA * (1.0 - bodyA);
  if (outA <= 0.001) discard;
  o = vec4(bodyA, shadA, 0.0, outA);
}`;

  /* ---------- 液态玻璃主体 ---------- */
  const FRAG_GLASS = `#version 300 es
precision highp float;
out vec4 o;

uniform vec2  uRes;
uniform vec2  uCenter;
uniform vec2  uHalf;
uniform vec2  uRotCS;      // (cos(rot), sin(rot))
uniform vec2  uGrainCS;    // (cos(grainAngle), sin(grainAngle))
uniform float uRadius;
uniform float uCorner;
uniform float uShape;
uniform float uBezel;      // 已夹紧的有效 bezel
uniform float uIor;        // 折射率（Snell 物理偏折用）
uniform float uThickK;     // 预计算 thicknessK
uniform float uBandW;      // 预计算折射带宽度
uniform float uReachPx;    // 预计算色散深度
uniform float uSplitPx;    // 预计算最大色散分离像素
uniform float uEdgeBend;
uniform float uEdgeAngle;
uniform float uRefract;
uniform float uMag;
uniform float uGlowWidth;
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

float vnoise(vec2 p){
  vec2 i = floor(p), f = fract(p);
  f = f * f * (3.0 - 2.0 * f);
  float a = hash21(i);
  float b = hash21(i + vec2(1.0, 0.0));
  float c = hash21(i + vec2(0.0, 1.0));
  float d = hash21(i + vec2(1.0, 1.0));
  return mix(mix(a, b, f.x), mix(c, d, f.x), f.y);
}

${SDF_COMMON}

/* 形状外法线：矩形/圆角/胶囊与椭圆全走解析梯度，三角形走中心差分 */
vec2 gradShape(vec2 p, vec2 b, float r, float n, float shape){
  if (shape < 0.5) {
    if (r > min(b.x, b.y) * 0.995) n = 2.0;
    vec2 q = abs(p) - b + r;
    vec2 s = vec2(p.x < 0.0 ? -1.0 : 1.0, p.y < 0.0 ? -1.0 : 1.0);
    if (q.x > 0.0 && q.y > 0.0) {
      if (abs(n - 2.0) < 0.01) return normalize(q) * s;
      vec2 gq;
      if (abs(n - 4.0) < 0.01) {
        gq = q * q * q;
      } else {
        float nm1 = max(n - 1.0, 0.01);
        gq = vec2(pow(q.x, nm1), pow(q.y, nm1));
      }
      float L = length(gq);
      return (L > 1e-6 ? gq / L : vec2(0.0, -1.0)) * s;
    }
    if (q.x > 0.0) return vec2(s.x, 0.0);
    if (q.y > 0.0) return vec2(0.0, s.y);
    return (q.x > q.y) ? vec2(s.x, 0.0) : vec2(0.0, s.y);
  }
  if (shape < 1.5) {
    vec2 a = max(b, vec2(1e-4));
    vec2 g = p / (a * a);
    float L = length(g);
    return L > 1e-6 ? g / L : vec2(0.0, -1.0);
  }
  float eps = 0.75;
  vec2 g = vec2(
    sdShapeEx(p + vec2(eps, 0.0), b, r, n, shape) - sdShapeEx(p - vec2(eps, 0.0), b, r, n, shape),
    sdShapeEx(p + vec2(0.0, eps), b, r, n, shape) - sdShapeEx(p - vec2(0.0, eps), b, r, n, shape)
  );
  float L = length(g);
  return L > 1e-5 ? g / L : vec2(0.0, -1.0);
}

vec3 applyGlassTint(vec3 col, float lum, vec3 tc, float tint) {
  vec3 wCol = mix(col, tc * (0.40 + 0.95 * lum), tint);
  float tMax = max(tc.r, max(tc.g, tc.b));
  float tMin = min(tc.r, min(tc.g, tc.b));
  float colored = clamp(((tMax - tMin) + (1.0 - tMax)) * 1.4, 0.0, 1.0);
  if (colored <= 0.001 || tint <= 0.001) return wCol;
  vec3 trans = col * mix(vec3(1.0), tc, clamp(tint * 1.15, 0.0, 1.0) * 0.92);
  vec3 body = tc * (0.35 + 0.55 * lum);
  vec3 cCol = mix(trans, body, clamp(tint * 0.72, 0.0, 1.0) * 0.85);
  return mix(wCol, cCol, colored);
}

void main(){
  vec2 fragPx = vec2(gl_FragCoord.x, uRes.y - gl_FragCoord.y);
  vec2 p = fragPx - uCenter;
  vec2 pScr = p;
  if (uRotCS.y != 0.0) {
    p = vec2(p.x * uRotCS.x + p.y * uRotCS.y, -p.x * uRotCS.y + p.y * uRotCS.x);
  }
  float sd = sdShapeEx(p, uHalf, uRadius, uCorner, uShape);

  /* ---------- 外侧：柔和投影（>0.75px 才进纯外阴影，消除 AA 边缘暗环） ---------- */
  if (sd > 0.75) {
    if (uShadow < 0.002 || sd > 48.0 + abs(uShadowY)) discard;
    float sdd = sdShapeEx(p - vec2(0.0, uShadowY), uHalf, uRadius, uCorner, uShape);
    float d = max(sdd, 0.0);
    float tight = exp(-(d * d) * (1.0 / 72.0));
    float soft  = exp(-(d * d) * (1.0 / 392.0));
    float a = uShadow * (soft * 0.45 + tight * 0.42) * uOpacity;
    a *= smoothstep(0.0, 24.0, min(min(fragPx.x, uRes.x - fragPx.x), min(fragPx.y, uRes.y - fragPx.y)));
    if (a < 0.002) discard;
    o = vec4(0.012, 0.016, 0.035, a);
    return;
  }

  float dist = max(-sd, 0.0);
  vec2 baseUv = gl_FragCoord.xy / uRes;
  vec3 col;

  /* ---------- 快路径：卡片平坦内区（无倒角弯折/色散/边缘高光，约占 70% 面积） ---------- */
  float edgeMax = max(max(uBandW, uReachPx), max(uBezel * 1.35, 2.7));
  if (dist >= edgeMax) {
    vec2 offPx = -pScr * (uMag * uThickK);
    vec2 uv = baseUv + vec2(offPx.x, -offPx.y) / uRes;
    col = (uBlurOn == 1) ? texture(uBlurTex, uv).rgb : texture(uSharp, uv).rgb;

    float lum = dot(col, vec3(0.2126, 0.7152, 0.0722));
    float satBoost = (uBlurOn == 1) ? 1.12 : 1.05;
    float brightGain = (uBlurOn == 1) ? 1.012 : 1.005;
    float brightBias = (uBlurOn == 1) ? 0.004 : 0.0;
    col = mix(vec3(lum), col, satBoost) * brightGain + brightBias;
    col = applyGlassTint(col, lum, uTintColor, uTint);
  } else {
    float t = clamp(dist / uBezel, 0.0, 1.0);
    vec2 grad = gradShape(p, uHalf, uRadius, uCorner, uShape);
    vec2 gScr = (uRotCS.y != 0.0)
      ? vec2(grad.x * uRotCS.x - grad.y * uRotCS.y, grad.x * uRotCS.y + grad.y * uRotCS.x)
      : grad;

    float band = 1.0 - smoothstep(0.0, 1.0, t);

    /* ---------- Apple iOS 26 Convex Squircle 曲面 + Snell 物理折射 ---------- */
    float ur = clamp(dist / uBandW, 0.0, 1.0);
    float oneMinusUr = 1.0 - ur;
    float v2 = oneMinusUr * oneMinusUr;
    float v4 = v2 * v2;
    float h = pow(max(1e-4, 1.0 - v4), 0.25);
    float slope = oneMinusUr > 0.0 ? pow(oneMinusUr, 1.15 + uEdgeAngle) / (h * h * h + 0.28) : 0.0;
    float tanI = slope * uEdgeBend * 1.65 * uThickK * uRefract;
    float sinI = tanI / sqrt(1.0 + tanI * tanI);
    float sinT = sinI / max(1.05, uIor);
    float cosT = sqrt(max(0.04, 1.0 - sinT * sinT));
    float bendPx = uBezel * 1.18 * min(2.2, 0.55 + 0.45 * uThickK * uRefract) * ((sinI - sinT) / cosT);
    bendPx = min(bendPx, min(uHalf.x, uHalf.y) * 0.52);
    vec2 offPx = -gScr * bendPx - pScr * (uMag * uThickK);
    vec2 offUv = vec2(offPx.x, -offPx.y) / uRes;

    /* ---------- 彩虹色散（随曲率自然浮现，且无色散时只采样 1 次） ---------- */
    float dispSlope = 0.35 + 0.65 * min(slope, 1.5);
    float dispPx = uSplitPx * (1.0 - smoothstep(uReachPx * 0.22, uReachPx, dist)) * dispSlope;
    vec2 uvMain = baseUv + offUv;

    if (uBlurOn == 1) {
      if (dispPx > 0.05) {
        vec2 dOffUv = vec2(-gScr.x, gScr.y) * dispPx / uRes;
        col.r = texture(uBlurTex, uvMain + dOffUv).r;
        col.g = texture(uBlurTex, uvMain).g;
        col.b = texture(uBlurTex, uvMain - dOffUv).b;
      } else {
        col = texture(uBlurTex, uvMain).rgb;
      }
      /* 边缘透镜带：保留清晰感同时同步应用色散，不再吞掉色散或造成重影 */
      float lt = clamp(dist / (uBezel * 1.35), 0.0, 1.0);
      if (lt < 0.999) {
        float lensBand = pow(max(1.0 - lt, 0.0), 0.9) * 0.85;
        vec2 uvLens = baseUv + vec2(-gScr.x * bendPx * 1.35 - pScr.x * (uMag * uThickK),
                                     gScr.y * bendPx * 1.35 + pScr.y * (uMag * uThickK)) / uRes;
        vec3 sharp;
        if (dispPx > 0.05) {
          vec2 dOffUv = vec2(-gScr.x, gScr.y) * dispPx / uRes;
          sharp.r = texture(uSharp, uvLens + dOffUv).r;
          sharp.g = texture(uSharp, uvLens).g;
          sharp.b = texture(uSharp, uvLens - dOffUv).b;
        } else {
          sharp = texture(uSharp, uvLens).rgb;
        }
        col = mix(col, sharp, lensBand);
      }
    } else {
      if (dispPx > 0.05) {
        vec2 dOffUv = vec2(-gScr.x, gScr.y) * dispPx / uRes;
        col.r = texture(uSharp, uvMain + dOffUv).r;
        col.g = texture(uSharp, uvMain).g;
        col.b = texture(uSharp, uvMain - dOffUv).b;
      } else {
        col = texture(uSharp, uvMain).rgb;
      }
    }

    /* ---------- 材质：克制提饱和 + 物理滤色着色 ---------- */
    float lum = dot(col, vec3(0.2126, 0.7152, 0.0722));
    float satBoost = (uBlurOn == 1) ? 1.12 : 1.05;
    float brightGain = (uBlurOn == 1) ? 1.012 : 1.005;
    float brightBias = (uBlurOn == 1) ? 0.004 : 0.0;
    col = mix(vec3(lum), col, satBoost) * brightGain + brightBias;
    col = applyGlassTint(col, lum, uTintColor, uTint);

    /* 柔和内壁厚感 + iOS 26 双峰菲涅尔亮边 */
    if (band > 0.001) {
      float innerDark = band * (0.25 + 0.75 * clamp(gScr.y, 0.0, 1.0));
      col *= 1.0 - uInner * 0.14 * innerDark;

      float ndl  = dot(gScr, uLight);
      float litS = ndl > 0.0 ? pow(ndl, 1.55) : 0.0;
      float litOpp = ndl < 0.0 ? pow(-ndl, 2.20) : 0.0;
      float fres = pow(band, uGlowWidth);

      col += vec3(fres * uSpec * (0.04 + 0.52 * litS + 0.24 * litOpp));

      /* 360° 超细液态玻璃外廓亮边 */
      if (dist < 1.65) {
        float rim = 1.0 - smoothstep(0.0, 1.60, dist);
        col += vec3(rim * uSpec * (0.12 + 0.68 * litS + 0.34 * litOpp));
      }
      /* 顶部极细受光倒角反光 */
      if (dist < 2.8 && gScr.y < 0.0) {
        float topRim = (1.0 - smoothstep(0.0, 2.75, dist)) * (-gScr.y);
        col += vec3(topRim * uSpec * 0.16);
      }
    }
  }

  /* ---------- 表面纹理（uGrain 为 0 时跳过） ---------- */
  if (uGrain > 0.001) {
    vec2 rp = vec2(uGrainCS.x * p.x - uGrainCS.y * p.y, uGrainCS.y * p.x + uGrainCS.x * p.y);
    float gs = max(uGrainScale, 0.2);
    vec2 gp = vec2(rp.x * 0.140, rp.y * 0.075) / gs;
    float g = vnoise(gp) * 0.62 + vnoise(gp * 2.35 + 7.3) * 0.38 - 0.5;
    col += g * 0.15 * uGrain;
  }

  float alpha = (1.0 - smoothstep(-0.75, 0.75, sd)) * uOpacity;
  o = vec4(col, alpha);
}`;

  function compile(gl, type, src) {
    const s = gl.createShader(type);
    gl.shaderSource(s, src);
    gl.compileShader(s);
    if (!gl.getShaderParameter(s, gl.COMPILE_STATUS)) {
      const log = gl.getShaderInfoLog(s);
      gl.deleteShader(s);
      console.error(log, src.split('\n').map((l, i) => (i + 1) + ': ' + l).join('\n'));
      throw new Error('Shader compile failed: ' + log);
    }
    return s;
  }

  function program(gl, vs, fs) {
    const p = gl.createProgram();
    const sv = compile(gl, gl.VERTEX_SHADER, vs);
    const sf = compile(gl, gl.FRAGMENT_SHADER, fs);
    gl.attachShader(p, sv);
    gl.attachShader(p, sf);
    gl.linkProgram(p);
    gl.deleteShader(sv);
    gl.deleteShader(sf);
    if (!gl.getProgramParameter(p, gl.LINK_STATUS)) {
      const log = gl.getProgramInfoLog(p);
      gl.deleteProgram(p);
      throw new Error('Link failed: ' + log);
    }
    return p;
  }

  function getUniforms(gl, prog, names) {
    const map = Object.create(null);
    for (let i = 0; i < names.length; i++) map[names[i]] = gl.getUniformLocation(prog, names[i]);
    return map;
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
      this.contextLost = false;
      this._onLost = (e) => { e.preventDefault(); this.contextLost = true; };
      this._onRestored = () => { this.contextLost = false; };
      canvas.addEventListener('webglcontextlost', this._onLost, false);
      canvas.addEventListener('webglcontextrestored', this._onRestored, false);

      this.width = 1920; this.height = 1080;
      this.cards = [];
      this.background = { type: 'color', color: '#1b1e2b' };
      this._bgCanvas = document.createElement('canvas');
      this.bg2d = this._bgCanvas.getContext('2d', { willReadFrequently: false });
      this._bgCanvasSynced = false;
      this.bgDirty = true;
      this._bgVer = 0;
      this._blurCache = { ver: -1, radius: -1, scissored: false, tex: null };
      this._maxTex = this.gl_.getParameter(this.gl_.MAX_TEXTURE_SIZE) || 4096;
      this._initGL();
    }

    get bgCanvas() {
      if (!this._bgCanvasSynced) this._syncBgCanvas2D();
      return this._bgCanvas;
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

      this._u = {
        bg: getUniforms(gl, this.progBg, ['uTex']),
        present: getUniforms(gl, this.progPresent, ['uTex']),
        presentA: getUniforms(gl, this.progPresentA, ['uScene', 'uMask', 'uAlpha']),
        compose: getUniforms(gl, this.progCompose, ['uScene', 'uMask', 'uAlphaMode']),
        blur: getUniforms(gl, this.progBlur, ['uTex', 'uDir']),
        mask: getUniforms(gl, this.progMask, ['uRes', 'uCenter', 'uHalf', 'uRotCS', 'uRadius', 'uCorner', 'uShape', 'uOpacity', 'uShadow', 'uShadowY']),
        glass: getUniforms(gl, this.progGlass, [
          'uRes', 'uCenter', 'uHalf', 'uRotCS', 'uGrainCS', 'uRadius', 'uCorner', 'uShape',
          'uBezel', 'uIor', 'uThickK', 'uBandW', 'uReachPx', 'uSplitPx',
          'uEdgeBend', 'uEdgeAngle', 'uRefract', 'uMag', 'uGlowWidth', 'uGrainScale',
          'uTint', 'uTintColor', 'uSpec', 'uShadow', 'uShadowY', 'uOpacity',
          'uInner', 'uGrain', 'uLight', 'uBlurOn', 'uSharp', 'uBlurTex'
        ])
      };

      // 绑定固定采样器槽位（每个 program 只设一次）
      gl.useProgram(this.progBg); gl.uniform1i(this._u.bg.uTex, 0);
      gl.useProgram(this.progPresent); gl.uniform1i(this._u.present.uTex, 0);
      gl.useProgram(this.progPresentA); gl.uniform1i(this._u.presentA.uScene, 0); gl.uniform1i(this._u.presentA.uMask, 1);
      gl.useProgram(this.progCompose); gl.uniform1i(this._u.compose.uScene, 0); gl.uniform1i(this._u.compose.uMask, 1);
      gl.useProgram(this.progBlur); gl.uniform1i(this._u.blur.uTex, 0);
      gl.useProgram(this.progGlass); gl.uniform1i(this._u.glass.uSharp, 0); gl.uniform1i(this._u.glass.uBlurTex, 1);

      const quad = new Float32Array([-1, -1, 3, -1, -1, 3]);
      this.vao = gl.createVertexArray();
      gl.bindVertexArray(this.vao);
      this._vbo = gl.createBuffer();
      gl.bindBuffer(gl.ARRAY_BUFFER, this._vbo);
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

    _deleteFbos() {
      const gl = this.gl_;
      [this.fbScene, this.fbSnap, this.fbMask, this.fbExp, this.fbBlurA, this.fbBlurB, this.fbBlurQA, this.fbBlurQB]
        .forEach(f => { if (f) { gl.deleteFramebuffer(f.fbo); gl.deleteTexture(f.tex); } });
      this.fbScene = this.fbSnap = this.fbMask = this.fbExp = null;
      this.fbBlurA = this.fbBlurB = this.fbBlurQA = this.fbBlurQB = null;
    }

    configure(w, h) {
      const gl = this.gl_;
      w = Math.max(2, Math.min(this._maxTex, Math.round(w)));
      h = Math.max(2, Math.min(this._maxTex, Math.round(h)));
      if (this._cw === w && this._ch === h && this.fbScene) {
        this.width = w; this.height = h;
        return;
      }
      this._cw = w; this._ch = h;
      this.width = w; this.height = h;
      if (this.canvas.width !== w) this.canvas.width = w;
      if (this.canvas.height !== h) this.canvas.height = h;
      this._deleteFbos();
      this.fbScene = this._fbo(w, h);
      this.fbSnap = this._fbo(w, h);
      this.fbMask = this._fbo(w, h);
      this.fbExp = this._fbo(w, h);
      const hw = Math.max(2, Math.round(w / 2)), hh = Math.max(2, Math.round(h / 2));
      this.fbBlurA = this._fbo(hw, hh);
      this.fbBlurB = this._fbo(hw, hh);
      const qw = Math.max(2, Math.round(w / 4)), qh = Math.max(2, Math.round(h / 4));
      this.fbBlurQA = this._fbo(qw, qh);
      this.fbBlurQB = this._fbo(qw, qh);
      this._bgCanvas.width = w; this._bgCanvas.height = h;
      this._bgCanvasSynced = false;
      this.bgDirty = true;
      this._blurCache.ver = -1;
    }

    setBackground(bg) {
      if (bg && !bg.type) bg.type = bg.layers ? 'layers' : (bg.el ? 'image' : 'color');
      this.background = bg || { type: 'color', color: '#1b1e2b' };
      this.bgDirty = true;
      this._bgCanvasSynced = false;
      this._blurCache.ver = -1;
    }

    setCards(cards) { this.cards = cards || []; }

    _syncBgCanvas2D() {
      const c = this.bg2d, W = this.width, H = this.height;
      if (this._bgCanvas.width !== W) this._bgCanvas.width = W;
      if (this._bgCanvas.height !== H) this._bgCanvas.height = H;
      const bg = this.background || { type: 'color', color: '#1b1e2b' };
      c.setTransform(1, 0, 0, 1, 0, 0);
      c.globalAlpha = 1;
      c.clearRect(0, 0, W, H);
      if (bg.type === 'color' || bg.type === 'gradient') {
        c.fillStyle = bg.color || bg.css || '#1b1e2b';
        c.fillRect(0, 0, W, H);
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
        const sw = src && (src.videoWidth || src.naturalWidth || src.width);
        const sh = src && (src.videoHeight || src.naturalHeight || src.height);
        if (sw && sh) {
          const s = Math.max(W / sw, H / sh);
          const dw = sw * s, dh = sh * s;
          c.drawImage(src, (W - dw) / 2, (H - dh) / 2, dw, dh);
        }
      }
      this._bgCanvasSynced = true;
    }

    _paintBackground() {
      const gl = this.gl_, W = this.width, H = this.height;
      const bg = this.background || { type: 'color', color: '#1b1e2b' };
      if (bg.type !== 'video') this.bgDirty = false;
      this._bgVer++;
      this._blurCache.ver = -1;

      /* 快路径：原图尺寸与画布一致（加载项常见场景），直接传给 GPU，跳过 2D canvas 拷贝 */
      if (bg.type === 'image' && bg.el) {
        const src = bg.el;
        const sw = src.naturalWidth || src.width;
        const sh = src.naturalHeight || src.height;
        if (sw === W && sh === H) {
          this._bgCanvasSynced = false;
          gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
          gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
          gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, src);
          return;
        }
      }

      this._syncBgCanvas2D();
      gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true);
      gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
      gl.texImage2D(gl.TEXTURE_2D, 0, gl.RGBA, gl.RGBA, gl.UNSIGNED_BYTE, this._bgCanvas);
    }

    _fullscreen() {
      const gl = this.gl_;
      gl.bindVertexArray(this.vao);
      gl.drawArrays(gl.TRIANGLES, 0, 3);
    }

    _cardBox(card) {
      const cw = Math.max(1, card.w || 1);
      const ch = Math.max(1, card.h || 1);
      let pad = Math.max((card.blur || 0) + 56, 72);
      if (card.rot) pad += (Math.hypot(cw, ch) - Math.min(cw, ch)) * 0.5;
      const x0 = Math.max(0, Math.floor((card.x || 0) - cw * 0.5 - pad));
      const y0 = Math.max(0, Math.floor((card.y || 0) - ch * 0.5 - pad));
      const x1 = Math.min(this.width, Math.ceil((card.x || 0) + cw * 0.5 + pad));
      const y1 = Math.min(this.height, Math.ceil((card.y || 0) + ch * 0.5 + pad));
      return { x0, y0, x1, y1 };
    }

    /**
     * 背景模糊：5-tap 双线性等价 9-tap 高斯。
     * - 大半径 (>=16) 自动降到 1/4 分辨率（像素数减少 4x 且更平滑无块状伪影）
     * - 静态背景在全屏模式下缓存复用（动画序列 / Studio 交互直接 0ms）
     * - 非缓存模式启用 Scissor 仅模糊卡片附近区域
     */
    _blurBackdrop(srcTex, radius, useCache, box) {
      const gl = this.gl_;
      if (useCache && this._blurCache.ver === this._bgVer && !this._blurCache.scissored &&
          Math.abs(this._blurCache.radius - radius) < 0.05 && this._blurCache.tex) {
        return this._blurCache.tex;
      }

      const quarter = radius >= 16;
      const A = quarter ? this.fbBlurQA : this.fbBlurA;
      const B = quarter ? this.fbBlurQB : this.fbBlurB;
      const bw = A.w, bh = A.h;
      const sx = bw / this.width, sy = bh / this.height;

      const useScissor = !useCache && box != null && ((box.x1 - box.x0) * (box.y1 - box.y0) < this.width * this.height * 0.72);
      let scX = 0, scY = 0, scW = bw, scH = bh;
      if (useScissor) {
        const margin = Math.ceil(radius * (quarter ? 0.45 : 0.75) + 12);
        const bx0 = Math.max(0, Math.floor(box.x0 * sx) - margin);
        const by0 = Math.max(0, Math.floor(box.y0 * sy) - margin);
        const bx1 = Math.min(bw, Math.ceil(box.x1 * sx) + margin);
        const by1 = Math.min(bh, Math.ceil(box.y1 * sy) + margin);
        scX = bx0; scY = bh - by1; scW = Math.max(1, bx1 - bx0); scH = Math.max(1, by1 - by0);
      }

      gl.disable(gl.BLEND);
      if (useScissor) { gl.enable(gl.SCISSOR_TEST); gl.scissor(scX, scY, scW, scH); }
      else gl.disable(gl.SCISSOR_TEST);

      // 1. 下采样
      if (quarter) {
        // 先 1/2 再 1/4（双线性金字塔，彻底杜绝高频文字闪烁/锯齿）
        const H = this.fbBlurA;
        if (useScissor) {
          const hx0 = Math.max(0, scX * 2 - 4), hy0 = Math.max(0, scY * 2 - 4);
          const hx1 = Math.min(H.w, (scX + scW) * 2 + 4), hy1 = Math.min(H.h, (scY + scH) * 2 + 4);
          gl.scissor(hx0, hy0, Math.max(1, hx1 - hx0), Math.max(1, hy1 - hy0));
        }
        gl.bindFramebuffer(gl.FRAMEBUFFER, H.fbo);
        gl.viewport(0, 0, H.w, H.h);
        gl.useProgram(this.progBg);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, srcTex);
        this._fullscreen();

        if (useScissor) gl.scissor(scX, scY, scW, scH);
        gl.bindFramebuffer(gl.FRAMEBUFFER, A.fbo);
        gl.viewport(0, 0, bw, bh);
        gl.bindTexture(gl.TEXTURE_2D, H.tex);
        this._fullscreen();
      } else {
        gl.bindFramebuffer(gl.FRAMEBUFFER, A.fbo);
        gl.viewport(0, 0, bw, bh);
        gl.useProgram(this.progBg);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, srcTex);
        this._fullscreen();
      }

      // 2. 5-tap 双线性可分离高斯（1~2 遍即非常柔和）
      const passes = radius >= 36 ? 3 : (radius >= 6 ? 2 : 1);
      const scaleDiv = quarter ? 4.0 : 2.0;
      const step = Math.max((radius / scaleDiv) / 3.5, 0.55) / Math.sqrt(passes) / bw;
      const stepY = step * (bw / bh);

      gl.useProgram(this.progBlur);
      const uDir = this._u.blur.uDir;
      gl.activeTexture(gl.TEXTURE0);

      for (let i = 0; i < passes; i++) {
        gl.bindFramebuffer(gl.FRAMEBUFFER, B.fbo);
        gl.viewport(0, 0, bw, bh);
        gl.bindTexture(gl.TEXTURE_2D, A.tex);
        gl.uniform2f(uDir, step, 0);
        this._fullscreen();

        gl.bindFramebuffer(gl.FRAMEBUFFER, A.fbo);
        gl.viewport(0, 0, bw, bh);
        gl.bindTexture(gl.TEXTURE_2D, B.tex);
        gl.uniform2f(uDir, 0, stepY);
        this._fullscreen();
      }

      if (useScissor) gl.disable(gl.SCISSOR_TEST);
      if (useCache) {
        this._blurCache.ver = this._bgVer;
        this._blurCache.radius = radius;
        this._blurCache.scissored = false;
        this._blurCache.tex = A.tex;
      }
      return A.tex;
    }

    render(timeMs, opts) {
      const gl = this.gl_;
      if (this.contextLost || gl.isContextLost()) throw new Error('WebGL context lost');
      if (this.bgDirty || (this.background && this.background.type === 'video')) this._paintBackground();

      const doPresent = !opts || opts.present !== false;
      const cacheFullBlur = Boolean(opts && opts.cacheBlur);

      gl.disable(gl.DEPTH_TEST);
      gl.disable(gl.CULL_FACE);
      gl.disable(gl.SCISSOR_TEST);

      // 1. 背景拷贝到 fbScene
      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbScene.fbo);
      gl.viewport(0, 0, this.width, this.height);
      gl.disable(gl.BLEND);
      gl.useProgram(this.progBg);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.bgTex);
      this._fullscreen();

      // 2. 逐卡片合成
      let drawn = 0;
      const UG = this._u.glass;

      for (let ci = 0; ci < this.cards.length; ci++) {
        const card = this.cards[ci];
        if (!card || card.visible === false) continue;

        const cw = Math.max(1, card.w || 1);
        const ch = Math.max(1, card.h || 1);
        const box = this._cardBox(card);
        if (box.x1 <= box.x0 || box.y1 <= box.y0) continue;

        /* 第 0 张卡片直接以 bgTex 为快照，省掉一整次全屏 blitFramebuffer！ */
        let sharpTex;
        if (drawn === 0) {
          sharpTex = this.bgTex;
        } else {
          // 后续卡片仅拷贝卡片附近区域
          const bx0 = box.x0, bx1 = box.x1;
          const by0 = this.height - box.y1, by1 = this.height - box.y0;
          gl.bindFramebuffer(gl.READ_FRAMEBUFFER, this.fbScene.fbo);
          gl.bindFramebuffer(gl.DRAW_FRAMEBUFFER, this.fbSnap.fbo);
          gl.blitFramebuffer(bx0, by0, bx1, by1, bx0, by0, bx1, by1, gl.COLOR_BUFFER_BIT, gl.NEAREST);
          gl.bindFramebuffer(gl.READ_FRAMEBUFFER, null);
          gl.bindFramebuffer(gl.DRAW_FRAMEBUFFER, null);
          sharpTex = this.fbSnap.tex;
        }

        const blurVal = card.blur ?? 18;
        let blurTex = this.fbBlurA.tex;
        if (blurVal > 0.4) {
          // 静态背景第 0 张卡：若显式要求缓存或 Studio 持续帧，复用全屏模糊（0ms）；否则按卡片 scissor 模糊
          const useCache = (drawn === 0) && (this.background.type !== 'video') && (cacheFullBlur || this.cards.length >= 1 && (this._blurCache.ver === this._bgVer && Math.abs(this._blurCache.radius - blurVal) < 0.05));
          blurTex = this._blurBackdrop(sharpTex, blurVal, useCache || cacheFullBlur && drawn === 0, box);
        }

        gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbScene.fbo);
        gl.viewport(0, 0, this.width, this.height);
        gl.enable(gl.BLEND);
        gl.blendFuncSeparate(gl.SRC_ALPHA, gl.ONE_MINUS_SRC_ALPHA, gl.ONE, gl.ONE_MINUS_SRC_ALPHA);
        gl.enable(gl.SCISSOR_TEST);
        gl.scissor(box.x0, this.height - box.y1, box.x1 - box.x0, box.y1 - box.y0);

        const halfW = cw * 0.5, halfH = ch * 0.5;
        const minHalf = Math.min(halfW, halfH);
        const rRaw = card.r != null ? card.r : 36;
        const radius = Math.max(0, Math.min(rRaw, minHalf));
        const rot = card.rot || 0;
        const bezelCap = minHalf * 0.55;
        const bezel = Math.max(1.0, Math.min(card.bezel ?? 18, Math.max(bezelCap, 1.0)));
        const ior = card.ior ?? 1.5;
        const thickness = card.thickness ?? 40;
        const iorK = Math.max(0.25, Math.min(2.2, (ior - 1.0) / 0.52));
        const thickK = (thickness / 40.0) * iorK;
        let bandW = bezel * 1.45;
        if (radius > 1.0) bandW = Math.min(bandW, radius * 0.95);
        bandW = Math.max(bandW, 0.001);
        const depth = Math.max(0.0, Math.min(1.0, card.dispDepth ?? 0.0));
        const reachPx = 6.0 + (Math.max(bandW * 3.4, 12.0) - 6.0) * depth;
        const disp = card.dispersion ?? 0.35;
        const splitPx = Math.min(disp * (7.0 + 15.0 * depth) * thickK, minHalf * 0.45);
        const gAngle = card.grainAngle ?? 0.0;

        gl.useProgram(this.progGlass);
        gl.uniform2f(UG.uRes, this.width, this.height);
        gl.uniform2f(UG.uCenter, card.x || 0, card.y || 0);
        gl.uniform2f(UG.uHalf, halfW, halfH);
        gl.uniform2f(UG.uRotCS, rot ? Math.cos(rot) : 1.0, rot ? Math.sin(rot) : 0.0);
        gl.uniform2f(UG.uGrainCS, gAngle ? Math.cos(gAngle) : 1.0, gAngle ? Math.sin(gAngle) : 0.0);
        gl.uniform1f(UG.uRadius, radius);
        gl.uniform1f(UG.uCorner, card.corner ?? 4.0);
        gl.uniform1f(UG.uShape, card.shape != null ? card.shape : (card.ellipse ? 1.0 : 0.0));
        gl.uniform1f(UG.uBezel, bezel);
        gl.uniform1f(UG.uIor, Math.max(1.05, Math.min(2.4, card.ior ?? 1.52)));
        gl.uniform1f(UG.uThickK, thickK);
        gl.uniform1f(UG.uBandW, bandW);
        gl.uniform1f(UG.uReachPx, reachPx);
        gl.uniform1f(UG.uSplitPx, splitPx);
        gl.uniform1f(UG.uEdgeBend, card.edgeBend ?? 0.85);
        gl.uniform1f(UG.uEdgeAngle, card.edgeAngle ?? 1.15);
        gl.uniform1f(UG.uRefract, card.refract ?? 1.0);
        gl.uniform1f(UG.uMag, card.mag ?? 0.013);
        gl.uniform1f(UG.uGlowWidth, card.glowWidth ?? 3.2);
        gl.uniform1f(UG.uGrainScale, card.grainScale ?? 1.31);
        gl.uniform1f(UG.uTint, card.tint ?? 0.12);
        const tc = card.tintColor || [1, 1, 1];
        gl.uniform3f(UG.uTintColor, tc[0], tc[1], tc[2]);
        gl.uniform1f(UG.uSpec, card.spec ?? 0.85);
        gl.uniform1f(UG.uShadow, card.shadow ?? 0.5);
        gl.uniform1f(UG.uShadowY, card.shadowY ?? 14);
        gl.uniform1f(UG.uOpacity, card.opacity ?? 1);
        gl.uniform1f(UG.uInner, card.inner ?? 0.5);
        gl.uniform1f(UG.uGrain, card.grain ?? 0.55);
        const L = card.light || [-0.55, -0.83];
        const ln = Math.hypot(L[0], L[1]) || 1;
        gl.uniform2f(UG.uLight, L[0] / ln, L[1] / ln);
        gl.uniform1i(UG.uBlurOn, blurVal > 0.4 ? 1 : 0);
        gl.activeTexture(gl.TEXTURE0);
        gl.bindTexture(gl.TEXTURE_2D, sharpTex);
        gl.activeTexture(gl.TEXTURE1);
        gl.bindTexture(gl.TEXTURE_2D, blurTex);
        this._fullscreen();
        gl.disable(gl.SCISSOR_TEST);
        drawn++;
      }

      if (!doPresent) return;

      // 3. 呈现
      gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      gl.viewport(0, 0, this.width, this.height);
      gl.disable(gl.BLEND);
      gl.clearColor(0, 0, 0, 0);
      gl.clear(gl.COLOR_BUFFER_BIT);
      gl.useProgram(this.progPresent);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      this._fullscreen();
    }

    _buildMask() {
      const gl = this.gl_;
      const W = this.width, H = this.height;
      const UM = this._u.mask;
      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbMask.fbo);
      gl.viewport(0, 0, W, H);
      gl.disable(gl.SCISSOR_TEST);
      gl.clearColor(0, 0, 0, 0);
      gl.clear(gl.COLOR_BUFFER_BIT);
      gl.enable(gl.BLEND);
      gl.blendEquation(gl.MAX);
      gl.useProgram(this.progMask);
      gl.uniform2f(UM.uRes, W, H);
      for (let i = 0; i < this.cards.length; i++) {
        const card = this.cards[i];
        if (!card || card.visible === false) continue;
        const cw = Math.max(1, card.w || 1), ch = Math.max(1, card.h || 1);
        const rot = card.rot || 0;
        const sh = card.shadow ?? 0.5;
        const shY = card.shadowY ?? 14;
        const pad = (sh > 0.002 ? 48 + Math.abs(shY) : 4) + (rot ? (Math.hypot(cw, ch) - Math.min(cw, ch)) * 0.5 : 0);
        const x0 = Math.max(0, Math.floor((card.x || 0) - cw * 0.5 - pad));
        const y0 = Math.max(0, Math.floor((card.y || 0) - ch * 0.5 - pad));
        const x1 = Math.min(W, Math.ceil((card.x || 0) + cw * 0.5 + pad));
        const y1 = Math.min(H, Math.ceil((card.y || 0) + ch * 0.5 + pad));
        if (x1 <= x0 || y1 <= y0) continue;
        gl.enable(gl.SCISSOR_TEST);
        gl.scissor(x0, H - y1, x1 - x0, y1 - y0);
        const rRaw = card.r != null ? card.r : 36;
        gl.uniform2f(UM.uCenter, card.x || 0, card.y || 0);
        gl.uniform2f(UM.uHalf, cw * 0.5, ch * 0.5);
        gl.uniform2f(UM.uRotCS, rot ? Math.cos(rot) : 1.0, rot ? Math.sin(rot) : 0.0);
        gl.uniform1f(UM.uRadius, Math.max(0, Math.min(rRaw, Math.min(cw, ch) * 0.5)));
        gl.uniform1f(UM.uCorner, card.corner ?? 4.0);
        gl.uniform1f(UM.uShape, card.shape != null ? card.shape : (card.ellipse ? 1.0 : 0.0));
        gl.uniform1f(UM.uOpacity, card.opacity ?? 1.0);
        gl.uniform1f(UM.uShadow, sh);
        gl.uniform1f(UM.uShadowY, shY);
        this._fullscreen();
      }
      gl.blendEquation(gl.FUNC_ADD);
      gl.disable(gl.SCISSOR_TEST);
      gl.disable(gl.BLEND);
    }

    /* 直接画到画布（透明底），省掉 readPixels → putImageData 的往返 */
    present({ alpha = false } = {}) {
      const gl = this.gl_;
      const W = this.width, H = this.height;
      if (alpha) this._buildMask();

      gl.bindFramebuffer(gl.FRAMEBUFFER, null);
      gl.viewport(0, 0, W, H);
      gl.disable(gl.BLEND);
      gl.disable(gl.SCISSOR_TEST);
      gl.clearColor(0, 0, 0, 0);
      gl.clear(gl.COLOR_BUFFER_BIT);
      gl.useProgram(this.progPresentA);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      gl.activeTexture(gl.TEXTURE1);
      gl.bindTexture(gl.TEXTURE_2D, this.fbMask.tex);
      gl.uniform1f(this._u.presentA.uAlpha, alpha ? 1 : 0);
      this._fullscreen();
    }

    /* 导出：alpha=true 时输出透明背景（RGB 仍带折射后的背景色） */
    capture({ alpha = false, scale = 1 } = {}) {
      const gl = this.gl_;
      const W = this.width, H = this.height;
      if (alpha) this._buildMask();

      gl.bindFramebuffer(gl.FRAMEBUFFER, this.fbExp.fbo);
      gl.viewport(0, 0, W, H);
      gl.disable(gl.BLEND);
      gl.disable(gl.SCISSOR_TEST);
      gl.useProgram(this.progCompose);
      gl.activeTexture(gl.TEXTURE0);
      gl.bindTexture(gl.TEXTURE_2D, this.fbScene.tex);
      gl.activeTexture(gl.TEXTURE1);
      gl.bindTexture(gl.TEXTURE_2D, this.fbMask.tex);
      gl.uniform1f(this._u.compose.uAlphaMode, alpha ? 1 : 0);
      this._fullscreen();

      const px = new Uint8Array(W * H * 4);
      gl.readPixels(0, 0, W, H, gl.RGBA, gl.UNSIGNED_BYTE, px);
      gl.bindFramebuffer(gl.FRAMEBUFFER, null);

      const out = document.createElement('canvas');
      out.width = W; out.height = H;
      const ctx = out.getContext('2d');
      const img = ctx.createImageData(W, H);
      const row = W * 4;
      for (let y = 0; y < H; y++) {
        img.data.set(px.subarray((H - 1 - y) * row, (H - y) * row), y * row);
      }
      ctx.putImageData(img, 0, 0);

      if (scale && scale !== 1 && scale > 0) {
        const sw = Math.max(1, Math.round(W * scale)), sh = Math.max(1, Math.round(H * scale));
        const scaled = document.createElement('canvas');
        scaled.width = sw; scaled.height = sh;
        scaled.getContext('2d').drawImage(out, 0, 0, sw, sh);
        return scaled;
      }
      return out;
    }

    dispose() {
      const gl = this.gl_;
      if (!gl) return;
      this.canvas.removeEventListener('webglcontextlost', this._onLost, false);
      this.canvas.removeEventListener('webglcontextrestored', this._onRestored, false);
      this._deleteFbos();
      [this.progBg, this.progPresent, this.progPresentA, this.progCompose,
       this.progBlur, this.progMask, this.progGlass].forEach(p => { if (p) gl.deleteProgram(p); });
      if (this.bgTex) gl.deleteTexture(this.bgTex);
      if (this._vbo) gl.deleteBuffer(this._vbo);
      if (this.vao) gl.deleteVertexArray(this.vao);
      this.gl_ = this.gl = null;
    }
  }

  global.LiquidGlass = LiquidGlass;
})(window);
