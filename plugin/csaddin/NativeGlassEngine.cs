using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace LiquidGlassAddin
{
    /// <summary>
    /// 原生多线程液态玻璃渲染引擎（纯 .NET 4.8 unsafe + Parallel.For，零外部依赖、零无头浏览器进程）。
    /// 与 studio/engine.js 数学公式 1:1 对齐：
    /// - 圆角/超椭圆/胶囊解析 SDF 与梯度（n=2/n=4 零 pow 展开）+ 椭圆解析梯度 + 三角形中心差分
    /// - O(1) 任意半径 3-Pass 滑动窗口高斯近似模糊（1/2 & 1/4 金字塔 + 静态背景缓存）
    /// - 平坦内核快路径（跳过 ~70% 像素的边缘折射/色散/高光）
    /// - 完整透明外投影与无暗环 AA 边缘输出；动画模式直出 BGRA32 供 Mp4Writer 零拷贝写入
    /// </summary>
    internal static unsafe class NativeGlassEngine
    {
        internal sealed class CardSpec
        {
            public float X, Y, W, H, R, Corner, Shape, Rot;
            public float Bezel, Thickness, Ior, Blur;
            public float EdgeBend, EdgeAngle, Refract, Mag;
            public float Dispersion, DispDepth, GlowWidth;
            public float Grain, GrainAngle, GrainScale;
            public float Tint, Spec, Shadow, ShadowY, Inner, Opacity;
            public float TintR, TintG, TintB;
            public float LightX, LightY;
            public float BgDarken, BgLighten, Desaturate;

            public static CardSpec FromDict(Dictionary<string, object> d)
            {
                var c = new CardSpec
                {
                    X = F(d, "x", 0),
                    Y = F(d, "y", 0),
                    W = Math.Max(1f, F(d, "w", 100)),
                    H = Math.Max(1f, F(d, "h", 100)),
                    R = F(d, "r", 36),
                    Corner = F(d, "corner", 4f),
                    Shape = F(d, "shape", 0f),
                    Rot = F(d, "rot", 0f),
                    Bezel = F(d, "bezel", 18f),
                    Thickness = F(d, "thickness", 40f),
                    Ior = F(d, "ior", 1.52f),
                    Blur = F(d, "blur", 0f),
                    EdgeBend = F(d, "edgeBend", 0.85f),
                    EdgeAngle = F(d, "edgeAngle", 1.15f),
                    Refract = F(d, "refract", 1.0f),
                    Mag = F(d, "mag", 0.013f),
                    Dispersion = F(d, "dispersion", 0.35f),
                    DispDepth = F(d, "dispDepth", 0f),
                    GlowWidth = F(d, "glowWidth", 3.2f),
                    Grain = F(d, "grain", 0.55f),
                    GrainAngle = F(d, "grainAngle", 0f),
                    GrainScale = F(d, "grainScale", 1.31f),
                    Tint = F(d, "tint", 0.12f),
                    Spec = F(d, "spec", 0.85f),
                    Shadow = F(d, "shadow", 0.5f),
                    ShadowY = F(d, "shadowY", 14f),
                    Inner = F(d, "inner", 0.5f),
                    Opacity = F(d, "opacity", 1f),
                    TintR = 1f, TintG = 1f, TintB = 1f,
                    LightX = -0.55f, LightY = -0.83f,
                    BgDarken = F(d, "bgDarken", 0f),
                    BgLighten = F(d, "bgLighten", 0f),
                    Desaturate = F(d, "desaturate", 0f)
                };

                object tcObj;
                if (d != null && d.TryGetValue("tintColor", out tcObj) && tcObj != null)
                {
                    var da = tcObj as double[];
                    if (da != null && da.Length >= 3) { c.TintR = (float)da[0]; c.TintG = (float)da[1]; c.TintB = (float)da[2]; }
                    else
                    {
                        var list = tcObj as System.Collections.IList;
                        if (list != null && list.Count >= 3)
                        {
                            c.TintR = (float)GlassParams.ToD(list[0], 1);
                            c.TintG = (float)GlassParams.ToD(list[1], 1);
                            c.TintB = (float)GlassParams.ToD(list[2], 1);
                        }
                    }
                }

                object lObj;
                if (d != null && d.TryGetValue("light", out lObj) && lObj != null)
                {
                    float lx = c.LightX, ly = c.LightY;
                    var da = lObj as double[];
                    if (da != null && da.Length >= 2) { lx = (float)da[0]; ly = (float)da[1]; }
                    else
                    {
                        var list = lObj as System.Collections.IList;
                        if (list != null && list.Count >= 2)
                        {
                            lx = (float)GlassParams.ToD(list[0], -0.55);
                            ly = (float)GlassParams.ToD(list[1], -0.83);
                        }
                    }
                    float ln = (float)Math.Sqrt(lx * lx + ly * ly);
                    if (ln > 1e-6f) { c.LightX = lx / ln; c.LightY = ly / ln; }
                }
                return c;
            }

            private static float F(Dictionary<string, object> d, string k, float def)
            {
                if (d == null) return def;
                object v;
                if (!d.TryGetValue(k, out v) || v == null) return def;
                return (float)GlassParams.ToD(v, def);
            }
        }

        /// <summary>内存 BGRA 图像缓冲（32bpp，行步长 = Width * 4）。</summary>
        internal sealed class BgraSurface
        {
            public readonly int Width;
            public readonly int Height;
            public readonly byte[] Pixels; // BGRA 顺序

            public BgraSurface(int w, int h)
            {
                Width = w;
                Height = h;
                Pixels = new byte[w * h * 4];
            }

            public BgraSurface(int w, int h, byte[] pixels)
            {
                Width = w;
                Height = h;
                Pixels = pixels;
            }

            public static BgraSurface FromFile(string path)
            {
                using (var bmp = new Bitmap(path))
                    return FromBitmap(bmp);
            }

            public static BgraSurface FromBitmap(Bitmap bmp)
            {
                int w = bmp.Width, h = bmp.Height;
                var surf = new BgraSurface(w, h);
                var rect = new Rectangle(0, 0, w, h);
                var data = bmp.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                try
                {
                    int rowBytes = w * 4;
                    fixed (byte* dstBase = surf.Pixels)
                    {
                        byte* srcBase = (byte*)data.Scan0;
                        int stride = data.Stride;
                        for (int y = 0; y < h; y++)
                            Buffer.MemoryCopy(srcBase + (long)y * stride, dstBase + (long)y * rowBytes, rowBytes, rowBytes);
                    }
                }
                finally { bmp.UnlockBits(data); }
                return surf;
            }

            public BgraSurface Crop(int x0, int y0, int cw, int ch)
            {
                if (x0 < 0) { cw += x0; x0 = 0; }
                if (y0 < 0) { ch += y0; y0 = 0; }
                if (x0 + cw > Width) cw = Width - x0;
                if (y0 + ch > Height) ch = Height - y0;
                if (cw < 1 || ch < 1) return null;
                var dst = new BgraSurface(cw, ch);
                int srcStride = Width * 4;
                int dstStride = cw * 4;
                fixed (byte* sBase = Pixels)
                fixed (byte* dBase = dst.Pixels)
                {
                    for (int y = 0; y < ch; y++)
                    {
                        Buffer.MemoryCopy(
                            sBase + (long)(y0 + y) * srcStride + (long)x0 * 4,
                            dBase + (long)y * dstStride,
                            dstStride, dstStride);
                    }
                }
                return dst;
            }

            /// <summary>扫描非透明像素的紧包围盒并裁剪，返回紧贴精灵（若全透明返回 null）。</summary>
            public BgraSurface TrimTransparent(out int minX, out int minY)
            {
                int w = Width, h = Height;
                int x0 = w, y0 = h, x1 = -1, y1 = -1;
                fixed (byte* pBase = Pixels)
                {
                    for (int y = 0; y < h; y++)
                    {
                        byte* row = pBase + (long)y * w * 4;
                        for (int x = 0; x < w; x++)
                        {
                            if (row[x * 4 + 3] > 0)
                            {
                                if (x < x0) x0 = x;
                                if (x > x1) x1 = x;
                                if (y < y0) y0 = y;
                                if (y > y1) y1 = y;
                            }
                        }
                    }
                }
                if (x1 < x0 || y1 < y0)
                {
                    minX = 0; minY = 0;
                    return null;
                }
                // 四周各留 1px 安全透明边，便于后续双线性采样边缘平滑抗锯齿
                x0 = Math.Max(0, x0 - 1);
                y0 = Math.Max(0, y0 - 1);
                x1 = Math.Min(w - 1, x1 + 1);
                y1 = Math.Min(h - 1, y1 + 1);
                minX = x0;
                minY = y0;
                return Crop(x0, y0, x1 - x0 + 1, y1 - y0 + 1);
            }

            /// <summary>预乘 Alpha 双线性重采样（用于跨 DPI 精确匹配像素密度，绝不产生透明黑边）。</summary>
            public BgraSurface ResizeBilinear(int newW, int newH)
            {
                if (newW < 1) newW = 1;
                if (newH < 1) newH = 1;
                if (newW == Width && newH == Height) return this;

                var dst = new BgraSurface(newW, newH);
                int sw = Width, sh = Height;
                float sxScale = (float)sw / newW;
                float syScale = (float)sh / newH;

                fixed (byte* sBase = Pixels)
                fixed (byte* dBase = dst.Pixels)
                {
                    byte* sPtr = sBase;
                    byte* dPtr = dBase;
                    Parallel.For(0, newH, y =>
                    {
                        float fy = (y + 0.5f) * syScale - 0.5f;
                        int y0 = (int)Math.Floor(fy);
                        float ty = fy - y0;
                        int y1 = y0 + 1;
                        if (y0 < 0) { y0 = 0; ty = 0f; }
                        if (y1 >= sh) y1 = sh - 1;
                        if (y0 >= sh) y0 = sh - 1;

                        byte* r0 = sPtr + (long)y0 * sw * 4;
                        byte* r1 = sPtr + (long)y1 * sw * 4;
                        byte* dr = dPtr + (long)y * newW * 4;

                        for (int x = 0; x < newW; x++)
                        {
                            float fx = (x + 0.5f) * sxScale - 0.5f;
                            int x0 = (int)Math.Floor(fx);
                            float tx = fx - x0;
                            int x1 = x0 + 1;
                            if (x0 < 0) { x0 = 0; tx = 0f; }
                            if (x1 >= sw) x1 = sw - 1;
                            if (x0 >= sw) x0 = sw - 1;

                            int i00 = x0 * 4, i10 = x1 * 4;
                            float w00 = (1f - tx) * (1f - ty);
                            float w10 = tx * (1f - ty);
                            float w01 = (1f - tx) * ty;
                            float w11 = tx * ty;

                            float a00 = r0[i00 + 3] * w00;
                            float a10 = r0[i10 + 3] * w10;
                            float a01 = r1[i00 + 3] * w01;
                            float a11 = r1[i10 + 3] * w11;
                            float aSum = a00 + a10 + a01 + a11;

                            int di = x * 4;
                            if (aSum <= 0.001f)
                            {
                                dr[di] = 0; dr[di + 1] = 0; dr[di + 2] = 0; dr[di + 3] = 0;
                            }
                            else
                            {
                                float invA = 1f / aSum;
                                float b = (r0[i00] * a00 + r0[i10] * a10 + r1[i00] * a01 + r1[i10] * a11) * invA;
                                float g = (r0[i00 + 1] * a00 + r0[i10 + 1] * a10 + r1[i00 + 1] * a01 + r1[i10 + 1] * a11) * invA;
                                float r = (r0[i00 + 2] * a00 + r0[i10 + 2] * a10 + r1[i00 + 2] * a01 + r1[i10 + 2] * a11) * invA;
                                dr[di] = (byte)(b < 0f ? 0 : (b > 255f ? 255 : (int)(b + 0.5f)));
                                dr[di + 1] = (byte)(g < 0f ? 0 : (g > 255f ? 255 : (int)(g + 0.5f)));
                                dr[di + 2] = (byte)(r < 0f ? 0 : (r > 255f ? 255 : (int)(r + 0.5f)));
                                dr[di + 3] = (byte)(aSum < 0f ? 0 : (aSum > 255f ? 255 : (int)(aSum + 0.5f)));
                            }
                        }
                    });
                }
                return dst;
            }

            public byte[] ToPngBytes()
            {
                using (var bmp = new Bitmap(Width, Height, PixelFormat.Format32bppArgb))
                {
                    var data = bmp.LockBits(new Rectangle(0, 0, Width, Height), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                    try
                    {
                        int rowBytes = Width * 4;
                        fixed (byte* srcBase = Pixels)
                        {
                            byte* dstBase = (byte*)data.Scan0;
                            int stride = data.Stride;
                            for (int y = 0; y < Height; y++)
                                Buffer.MemoryCopy(srcBase + (long)y * rowBytes, dstBase + (long)y * stride, rowBytes, rowBytes);
                        }
                    }
                    finally { bmp.UnlockBits(data); }
                    using (var ms = new MemoryStream(Math.Max(16384, Width * Height)))
                    {
                        bmp.Save(ms, ImageFormat.Png);
                        return ms.ToArray();
                    }
                }
            }
        }

        /// <summary>
        /// 序列/会话级背景缓存：背景只解码一次，相同 blur 半径直接复用已模糊好的金字塔，
        /// 供动画录制（ShotSequence）和滑杆连续调参（LiveApply）实现 0ms 模糊。
        /// </summary>
        internal sealed class Session
        {
            public BgraSurface Bg;
            private float _cachedBlur = -1f;
            private BgraSurface _blurred;
            private byte[] _outBuf;
            private byte[] _outBuf2;

            public Session(BgraSurface bg)
            {
                Bg = bg;
            }

            /// <summary>切换当前帧底图（跨页动态切换时复用内部输出缓冲，避免重复分配）。</summary>
            public void SetBackground(BgraSurface bg)
            {
                Bg = bg;
                _blurred = null;
                _cachedBlur = -1f;
            }

            public BgraSurface GetBlurred(float radius)
            {
                if (radius <= 0.4f) return Bg;
                if (_blurred != null && Math.Abs(_cachedBlur - radius) < 0.05f) return _blurred;
                _blurred = BuildBlurPyramid(Bg, radius);
                _cachedBlur = radius;
                return _blurred;
            }

            /// <summary>渲染单帧（单张卡片）到内部复用的 BGRA 缓冲（零内存分配）。</summary>
            public byte[] RenderOpaqueFrame(Dictionary<string, object> cardDict)
            {
                int need = Bg.Width * Bg.Height * 4;
                if (_outBuf == null || _outBuf.Length != need) _outBuf = new byte[need];
                var card = CardSpec.FromDict(cardDict);
                BgraSurface blurSurf = card.Blur > 0.4f ? GetBlurred(card.Blur) : Bg;
                RenderCore(Bg, blurSurf, card, alphaExport: false, dstPixels: _outBuf);
                return _outBuf;
            }

            /// <summary>
            /// 多卡同画布按 Z 序依次叠加渲染到同一 BGRA 帧缓冲：
            /// 上层玻璃可直接折射下层已画好的玻璃，彻底消灭多块玻璃各自视频互相遮挡穿帮的问题。
            /// </summary>
            public byte[] RenderCardsOpaqueFrame(List<Dictionary<string, object>> cardDicts)
            {
                int need = Bg.Width * Bg.Height * 4;
                if (_outBuf == null || _outBuf.Length != need) _outBuf = new byte[need];
                if (cardDicts == null || cardDicts.Count == 0)
                {
                    Buffer.BlockCopy(Bg.Pixels, 0, _outBuf, 0, need);
                    return _outBuf;
                }
                if (cardDicts.Count == 1) return RenderOpaqueFrame(cardDicts[0]);

                if (_outBuf2 == null || _outBuf2.Length != need) _outBuf2 = new byte[need];

                // 先把第 0 张（最底层）画到 _outBuf
                var c0 = CardSpec.FromDict(cardDicts[0]);
                BgraSurface blur0 = c0.Blur > 0.4f ? GetBlurred(c0.Blur) : Bg;
                RenderCore(Bg, blur0, c0, alphaExport: false, dstPixels: _outBuf);

                byte[] curSrc = _outBuf;
                byte[] curDst = _outBuf2;
                int drawn = (c0.Opacity > 0.002f && c0.W >= 2f && c0.H >= 2f) ? 1 : 0;

                for (int i = 1; i < cardDicts.Count; i++)
                {
                    var ci = CardSpec.FromDict(cardDicts[i]);
                    if (ci.Opacity <= 0.002f || ci.W < 2f || ci.H < 2f) continue;

                    BgraSurface srcSurf = new BgraSurface(Bg.Width, Bg.Height, curSrc);
                    BgraSurface blurSurf;
                    if (ci.Blur > 0.4f)
                        blurSurf = drawn == 0 ? GetBlurred(ci.Blur) : BuildBlurPyramid(srcSurf, ci.Blur);
                    else
                        blurSurf = srcSurf;

                    RenderCore(srcSurf, blurSurf, ci, alphaExport: false, dstPixels: curDst);
                    byte[] tmp = curSrc; curSrc = curDst; curDst = tmp;
                    drawn++;
                }
                return curSrc;
            }

            /// <summary>
            /// 动态底图 + 多玻璃 Z 序混排帧渲染：
            /// 按真实 Z 序从底到顶依次叠画底层动画精灵与液态玻璃卡片，
            /// 让每一帧的玻璃都能实时折射下方正在运动/进退场/变色的背景元素！
            /// </summary>
            public byte[] RenderCompositeOpaqueFrame(List<CompositeLayer> layers)
            {
                int need = Bg.Width * Bg.Height * 4;
                if (_outBuf == null || _outBuf.Length != need) _outBuf = new byte[need];
                if (layers == null || layers.Count == 0)
                {
                    Buffer.BlockCopy(Bg.Pixels, 0, _outBuf, 0, need);
                    return _outBuf;
                }

                // 快路径：没有任何动态底层精灵时，直接走原有零拷贝缓存渲染路径
                bool hasAnySprite = false;
                for (int i = 0; i < layers.Count; i++)
                {
                    if (layers[i].IsSprite && layers[i].Sprite.Sprite != null && layers[i].Sprite.Opacity > 0.002)
                    {
                        hasAnySprite = true;
                        break;
                    }
                }
                if (!hasAnySprite)
                {
                    var onlyCards = new List<Dictionary<string, object>>(layers.Count);
                    for (int i = 0; i < layers.Count; i++)
                    {
                        if (!layers[i].IsSprite && layers[i].Card != null) onlyCards.Add(layers[i].Card);
                    }
                    return RenderCardsOpaqueFrame(onlyCards);
                }

                if (_outBuf2 == null || _outBuf2.Length != need) _outBuf2 = new byte[need];
                Buffer.BlockCopy(Bg.Pixels, 0, _outBuf, 0, need);

                byte[] curSrc = _outBuf;
                byte[] curDst = _outBuf2;
                bool bgDirty = false;

                for (int i = 0; i < layers.Count; i++)
                {
                    var lay = layers[i];
                    if (lay.IsSprite)
                    {
                        if (lay.Sprite.Sprite == null || lay.Sprite.Opacity <= 0.002) continue;
                        if (CompositeSpriteOntoBuffer(curSrc, Bg.Width, Bg.Height, lay.Sprite))
                            bgDirty = true;
                    }
                    else if (lay.Card != null)
                    {
                        var ci = CardSpec.FromDict(lay.Card);
                        if (ci.Opacity <= 0.002f || ci.W < 2f || ci.H < 2f) continue;

                        BgraSurface srcSurf = new BgraSurface(Bg.Width, Bg.Height, curSrc);
                        BgraSurface blurSurf;
                        if (ci.Blur > 0.4f)
                            blurSurf = !bgDirty ? GetBlurred(ci.Blur) : BuildBlurPyramid(srcSurf, ci.Blur);
                        else
                            blurSurf = srcSurf;

                        RenderCore(srcSurf, blurSurf, ci, alphaExport: false, dstPixels: curDst);
                        byte[] tmp = curSrc; curSrc = curDst; curDst = tmp;
                        bgDirty = true;
                    }
                }
                return curSrc;
            }
        }

        /// <summary>单帧底层动态背景精灵的变换与色彩参数。</summary>
        internal struct BgSpriteDraw
        {
            public BgraSurface Sprite;
            public double AnchorX, AnchorY;  // 精灵左上角相对形状中心 (BaseCx, BaseCy) 的未变换像素偏移
            public double Cx, Cy;            // 当前帧形状中心在裁切视频画布中的像素坐标
            public double ScaleX, ScaleY;
            public double DeltaRotDeg;
            public double Opacity;
            public double BgDarken, BgLighten, Desaturate;
            public double TintBoost;
            public bool HasTintOverride;
            public double TintR, TintG, TintB;
        }

        /// <summary>Z 序混排渲染层：底层动态精灵 或 液态玻璃卡片。</summary>
        internal sealed class CompositeLayer
        {
            public int ZOrder;
            public bool IsSprite;
            public BgSpriteDraw Sprite;
            public Dictionary<string, object> Card;
        }

        /// <summary>
        /// 把透明底层动态精灵按仿射变换（平移/缩放/旋转/透明/强调变色）高速叠画到当前帧 BGRA 缓冲。
        /// 仅遍历屏幕内紧包围盒并采用预乘 Alpha 双线性插值，兼顾 0.0px 精度与零黑边抗锯齿。
        /// </summary>
        private static bool CompositeSpriteOntoBuffer(byte[] dstBuf, int dstW, int dstH, BgSpriteDraw sp)
        {
            var src = sp.Sprite;
            if (src == null || sp.Opacity <= 0.002) return false;
            double sxScale = sp.ScaleX, syScale = sp.ScaleY;
            if (Math.Abs(sxScale) < 1e-4 || Math.Abs(syScale) < 1e-4) return false;

            int sw = src.Width, sh = src.Height;
            double rad = sp.DeltaRotDeg * Math.PI / 180.0;
            double cosA = Math.Cos(rad), sinA = Math.Sin(rad);

            // 精灵四角在未变换局部坐标（以形状中心为原点）
            double lx0 = sp.AnchorX, ly0 = sp.AnchorY;
            double lx1 = lx0 + sw, ly1 = ly0 + sh;

            // 前向映射四角到画布，求严格紧包围盒
            double[] cxs = { lx0 * sxScale, lx1 * sxScale, lx0 * sxScale, lx1 * sxScale };
            double[] cys = { ly0 * syScale, ly0 * syScale, ly1 * syScale, ly1 * syScale };
            double minX = double.MaxValue, maxX = double.MinValue;
            double minY = double.MaxValue, maxY = double.MinValue;
            for (int k = 0; k < 4; k++)
            {
                double wx = sp.Cx + cxs[k] * cosA - cys[k] * sinA;
                double wy = sp.Cy + cxs[k] * sinA + cys[k] * cosA;
                if (wx < minX) minX = wx; if (wx > maxX) maxX = wx;
                if (wy < minY) minY = wy; if (wy > maxY) maxY = wy;
            }

            int ix0 = Math.Max(0, (int)Math.Floor(minX) - 1);
            int iy0 = Math.Max(0, (int)Math.Floor(minY) - 1);
            int ix1 = Math.Min(dstW - 1, (int)Math.Ceiling(maxX) + 1);
            int iy1 = Math.Min(dstH - 1, (int)Math.Ceiling(maxY) + 1);
            if (ix1 < ix0 || iy1 < iy0) return false;

            float invSx = (float)(1.0 / sxScale);
            float invSy = (float)(1.0 / syScale);
            float fCos = (float)cosA;
            float fSin = (float)sinA;
            float fCx = (float)sp.Cx;
            float fCy = (float)sp.Cy;
            float fAx = (float)sp.AnchorX;
            float fAy = (float)sp.AnchorY;
            float fOp = (float)Math.Max(0.0, Math.Min(1.0, sp.Opacity));

            bool hasColorMod = sp.BgDarken > 0.002 || sp.BgLighten > 0.002 || sp.Desaturate > 0.002
                            || (sp.HasTintOverride && sp.TintBoost > 0.002);
            float fDark = (float)Math.Max(0.0, Math.Min(1.0, sp.BgDarken));
            float fLight = (float)Math.Max(0.0, Math.Min(1.0, sp.BgLighten));
            float fDesat = (float)Math.Max(0.0, Math.Min(1.0, sp.Desaturate));
            float fTintMix = sp.HasTintOverride ? (float)Math.Max(0.0, Math.Min(0.85, sp.TintBoost)) : 0f;
            float fTr = (float)(sp.TintR * 255.0);
            float fTg = (float)(sp.TintG * 255.0);
            float fTb = (float)(sp.TintB * 255.0);

            fixed (byte* sBase = src.Pixels)
            fixed (byte* dBase = dstBuf)
            {
                byte* sPtr = sBase;
                byte* dPtr = dBase;
                Parallel.For(iy0, iy1 + 1, y =>
                {
                    float dy = (y + 0.5f) - fCy;
                    byte* dRow = dPtr + (long)y * dstW * 4;
                    for (int x = ix0; x <= ix1; x++)
                    {
                        float dx = (x + 0.5f) - fCx;
                        // 逆旋转 + 逆缩放回精灵像素坐标
                        float ux = (dx * fCos + dy * fSin) * invSx - fAx - 0.5f;
                        float uy = (-dx * fSin + dy * fCos) * invSy - fAy - 0.5f;
                        if (ux < -1f || uy < -1f || ux >= sw || uy >= sh) continue;

                        int x0 = (int)Math.Floor(ux);
                        int y0 = (int)Math.Floor(uy);
                        float tx = ux - x0;
                        float ty = uy - y0;
                        int x1 = x0 + 1;
                        int y1 = y0 + 1;

                        float a00 = 0f, a10 = 0f, a01 = 0f, a11 = 0f;
                        float bSum = 0f, gSum = 0f, rSum = 0f;

                        if (y0 >= 0 && y0 < sh)
                        {
                            byte* r0 = sPtr + (long)y0 * sw * 4;
                            if (x0 >= 0 && x0 < sw)
                            {
                                int i = x0 * 4;
                                float w = (1f - tx) * (1f - ty);
                                float a = r0[i + 3] * w;
                                a00 = a; bSum += r0[i] * a; gSum += r0[i + 1] * a; rSum += r0[i + 2] * a;
                            }
                            if (x1 >= 0 && x1 < sw)
                            {
                                int i = x1 * 4;
                                float w = tx * (1f - ty);
                                float a = r0[i + 3] * w;
                                a10 = a; bSum += r0[i] * a; gSum += r0[i + 1] * a; rSum += r0[i + 2] * a;
                            }
                        }
                        if (y1 >= 0 && y1 < sh)
                        {
                            byte* r1 = sPtr + (long)y1 * sw * 4;
                            if (x0 >= 0 && x0 < sw)
                            {
                                int i = x0 * 4;
                                float w = (1f - tx) * ty;
                                float a = r1[i + 3] * w;
                                a01 = a; bSum += r1[i] * a; gSum += r1[i + 1] * a; rSum += r1[i + 2] * a;
                            }
                            if (x1 >= 0 && x1 < sw)
                            {
                                int i = x1 * 4;
                                float w = tx * ty;
                                float a = r1[i + 3] * w;
                                a11 = a; bSum += r1[i] * a; gSum += r1[i + 1] * a; rSum += r1[i + 2] * a;
                            }
                        }

                        float aSum = a00 + a10 + a01 + a11;
                        if (aSum <= 0.1f) continue;

                        float invA = 1f / aSum;
                        float sb = bSum * invA;
                        float sg = gSum * invA;
                        float sr = rSum * invA;

                        if (hasColorMod)
                        {
                            if (fDesat > 0.002f)
                            {
                                float lum = sr * 0.299f + sg * 0.587f + sb * 0.114f;
                                sr += (lum - sr) * fDesat;
                                sg += (lum - sg) * fDesat;
                                sb += (lum - sb) * fDesat;
                            }
                            if (fDark > 0.002f)
                            {
                                float mul = 1f - fDark * 0.55f;
                                sr *= mul; sg *= mul; sb *= mul;
                            }
                            if (fLight > 0.002f)
                            {
                                float add = fLight * 0.55f;
                                sr += (255f - sr) * add;
                                sg += (255f - sg) * add;
                                sb += (255f - sb) * add;
                            }
                            if (fTintMix > 0.002f)
                            {
                                sr += (fTr - sr) * fTintMix;
                                sg += (fTg - sg) * fTintMix;
                                sb += (fTb - sb) * fTintMix;
                            }
                        }

                        float alpha = (aSum * (1f / 255f)) * fOp;
                        if (alpha >= 0.996f)
                        {
                            int di = x * 4;
                            dRow[di] = (byte)(sb < 0f ? 0 : (sb > 255f ? 255 : (int)(sb + 0.5f)));
                            dRow[di + 1] = (byte)(sg < 0f ? 0 : (sg > 255f ? 255 : (int)(sg + 0.5f)));
                            dRow[di + 2] = (byte)(sr < 0f ? 0 : (sr > 255f ? 255 : (int)(sr + 0.5f)));
                            dRow[di + 3] = 255;
                        }
                        else if (alpha > 0.002f)
                        {
                            float inv = 1f - alpha;
                            int di = x * 4;
                            float ob = sb * alpha + dRow[di] * inv;
                            float og = sg * alpha + dRow[di + 1] * inv;
                            float or_ = sr * alpha + dRow[di + 2] * inv;
                            dRow[di] = (byte)(ob < 0f ? 0 : (ob > 255f ? 255 : (int)(ob + 0.5f)));
                            dRow[di + 1] = (byte)(og < 0f ? 0 : (og > 255f ? 255 : (int)(og + 0.5f)));
                            dRow[di + 2] = (byte)(or_ < 0f ? 0 : (or_ > 255f ? 255 : (int)(or_ + 0.5f)));
                            dRow[di + 3] = 255;
                        }
                    }
                });
            }
            return true;
        }

        /* ---------------- 内存级整页背景缓存（避免每次 LiveApply / StartAuto 重读 2880px JPEG） ---------------- */
        private static readonly object BgCacheLock = new object();
        private static string _cachedBgPath;
        private static DateTime _cachedBgWriteUtc;
        private static BgraSurface _cachedBgSurf;

        internal static BgraSurface GetOrLoadSlideBg(string bgPath)
        {
            if (string.IsNullOrEmpty(bgPath) || !File.Exists(bgPath)) return null;
            DateTime wt;
            try { wt = File.GetLastWriteTimeUtc(bgPath); } catch { return null; }
            lock (BgCacheLock)
            {
                if (_cachedBgSurf != null &&
                    string.Equals(_cachedBgPath, bgPath, StringComparison.OrdinalIgnoreCase) &&
                    _cachedBgWriteUtc == wt)
                {
                    return _cachedBgSurf;
                }
            }
            var loaded = BgraSurface.FromFile(bgPath);
            lock (BgCacheLock)
            {
                _cachedBgPath = bgPath;
                _cachedBgWriteUtc = wt;
                _cachedBgSurf = loaded;
            }
            return loaded;
        }

        internal static void InvalidateSlideBgCache(string bgPath)
        {
            lock (BgCacheLock)
            {
                if (bgPath == null || string.Equals(_cachedBgPath, bgPath, StringComparison.OrdinalIgnoreCase))
                {
                    _cachedBgPath = null;
                    _cachedBgSurf = null;
                }
            }
        }

        /* ---------------- 公开入口 ---------------- */

        /// <summary>直接从内存背景裁切并渲染为透明 PNG 字节（零临时文件、零浏览器）。</summary>
        internal static byte[] RenderCroppedPng(BgraSurface slideBg, int x0, int y0, int cw, int ch, Dictionary<string, object> cardDict)
        {
            var crop = slideBg.Crop(x0, y0, cw, ch);
            if (crop == null) return null;
            return RenderPng(crop, cardDict);
        }

        internal static byte[] RenderPngFromFile(string bgPath, Dictionary<string, object> cardDict)
        {
            var bg = BgraSurface.FromFile(bgPath);
            return RenderPng(bg, cardDict);
        }

        internal static byte[] RenderPng(BgraSurface bg, Dictionary<string, object> cardDict)
        {
            var card = CardSpec.FromDict(cardDict);
            BgraSurface blurSurf = card.Blur > 0.4f ? BuildBlurPyramid(bg, card.Blur) : bg;
            var outSurf = new BgraSurface(bg.Width, bg.Height);
            RenderCore(bg, blurSurf, card, alphaExport: true, dstPixels: outSurf.Pixels);
            return outSurf.ToPngBytes();
        }

        /* ---------------- O(1) 3-Pass 滑动窗口高斯模糊（带 1/2 与 1/4 金字塔） ---------------- */

        private static BgraSurface Downsample2x(BgraSurface src)
        {
            int sw = src.Width, sh = src.Height;
            int dw = Math.Max(2, (sw + 1) >> 1);
            int dh = Math.Max(2, (sh + 1) >> 1);
            var dst = new BgraSurface(dw, dh);
            fixed (byte* sBase = src.Pixels)
            fixed (byte* dBase = dst.Pixels)
            {
                byte* sp = sBase;
                byte* dp = dBase;
                int sStride = sw * 4;
                int dStride = dw * 4;
                Parallel.For(0, dh, y =>
                {
                    int sy0 = y << 1;
                    int sy1 = sy0 + 1 < sh ? sy0 + 1 : sh - 1;
                    byte* r0 = sp + (long)sy0 * sStride;
                    byte* r1 = sp + (long)sy1 * sStride;
                    byte* dr = dp + (long)y * dStride;
                    for (int x = 0; x < dw; x++)
                    {
                        int sx0 = (x << 1) * 4;
                        int sx1 = ((x << 1) + 1 < sw ? (x << 1) + 1 : sw - 1) * 4;
                        int dx = x * 4;
                        dr[dx]     = (byte)((r0[sx0]     + r0[sx1]     + r1[sx0]     + r1[sx1]     + 2) >> 2);
                        dr[dx + 1] = (byte)((r0[sx0 + 1] + r0[sx1 + 1] + r1[sx0 + 1] + r1[sx1 + 1] + 2) >> 2);
                        dr[dx + 2] = (byte)((r0[sx0 + 2] + r0[sx1 + 2] + r1[sx0 + 2] + r1[sx1 + 2] + 2) >> 2);
                        dr[dx + 3] = 255;
                    }
                });
            }
            return dst;
        }

        private static BgraSurface BuildBlurPyramid(BgraSurface src, float radius)
        {
            bool quarter = radius >= 16f && src.Width >= 16 && src.Height >= 16;
            BgraSurface work = Downsample2x(src);
            if (quarter) work = Downsample2x(work);

            float scale = quarter ? 0.25f : 0.5f;
            // 匹配 engine.js 的视觉模糊 sigma：3 遍 box blur 等效 sigma ≈ sqrt((2r+1)^2 - 1) / 2 * sqrt(3/12) ≈ r * 1.0
            float sigma = Math.Max(0.75f, radius * scale * 0.62f);
            int[] boxes = BoxesForGauss(sigma, 3);
            var tmp = new byte[work.Pixels.Length];

            for (int p = 0; p < 3; p++)
            {
                int r = (boxes[p] - 1) >> 1;
                if (r <= 0) continue;
                BoxBlurH(work.Pixels, tmp, work.Width, work.Height, r);
                BoxBlurV(tmp, work.Pixels, work.Width, work.Height, r);
            }
            return work;
        }

        private static int[] BoxesForGauss(float sigma, int n)
        {
            double wIdeal = Math.Sqrt((12.0 * sigma * sigma / n) + 1.0);
            int wl = (int)Math.Floor(wIdeal);
            if ((wl & 1) == 0) wl--;
            if (wl < 1) wl = 1;
            int wu = wl + 2;
            double mIdeal = (12.0 * sigma * sigma - n * wl * wl - 4 * n * wl - 3 * n) / (-4.0 * wl - 4.0);
            int m = (int)Math.Round(mIdeal);
            var sizes = new int[n];
            for (int i = 0; i < n; i++) sizes[i] = i < m ? wl : wu;
            return sizes;
        }

        private static void BoxBlurH(byte[] src, byte[] dst, int w, int h, int r)
        {
            float iarr = 1f / (r + r + 1);
            int stride = w * 4;
            fixed (byte* sBase = src)
            fixed (byte* dBase = dst)
            {
                byte* sp = sBase;
                byte* dp = dBase;
                Parallel.For(0, h, y =>
                {
                    byte* sr = sp + (long)y * stride;
                    byte* dr = dp + (long)y * stride;
                    int fvB = sr[0], fvG = sr[1], fvR = sr[2];
                    int lvOff = (w - 1) * 4;
                    int lvB = sr[lvOff], lvG = sr[lvOff + 1], lvR = sr[lvOff + 2];

                    int valB = (r + 1) * fvB;
                    int valG = (r + 1) * fvG;
                    int valR = (r + 1) * fvR;
                    for (int j = 0; j < r; j++)
                    {
                        int off = (j < w ? j : w - 1) * 4;
                        valB += sr[off]; valG += sr[off + 1]; valR += sr[off + 2];
                    }

                    int ti = 0;
                    int ri = r < w ? r : w - 1;
                    int li = 0;

                    int end1 = Math.Min(r + 1, w);
                    for (int x = 0; x < end1; x++)
                    {
                        int rOff = (ri < w ? ri : w - 1) * 4;
                        valB += sr[rOff] - fvB;
                        valG += sr[rOff + 1] - fvG;
                        valR += sr[rOff + 2] - fvR;
                        dr[ti] = (byte)(valB * iarr + 0.5f);
                        dr[ti + 1] = (byte)(valG * iarr + 0.5f);
                        dr[ti + 2] = (byte)(valR * iarr + 0.5f);
                        dr[ti + 3] = 255;
                        ti += 4; ri++;
                    }
                    int end2 = w - r;
                    for (int x = end1; x < end2; x++)
                    {
                        int rOff = ri * 4;
                        int lOff = li * 4;
                        valB += sr[rOff] - sr[lOff];
                        valG += sr[rOff + 1] - sr[lOff + 1];
                        valR += sr[rOff + 2] - sr[lOff + 2];
                        dr[ti] = (byte)(valB * iarr + 0.5f);
                        dr[ti + 1] = (byte)(valG * iarr + 0.5f);
                        dr[ti + 2] = (byte)(valR * iarr + 0.5f);
                        dr[ti + 3] = 255;
                        ti += 4; ri++; li++;
                    }
                    for (int x = Math.Max(end1, end2); x < w; x++)
                    {
                        int lOff = (li < w ? li : w - 1) * 4;
                        valB += lvB - sr[lOff];
                        valG += lvG - sr[lOff + 1];
                        valR += lvR - sr[lOff + 2];
                        dr[ti] = (byte)(valB * iarr + 0.5f);
                        dr[ti + 1] = (byte)(valG * iarr + 0.5f);
                        dr[ti + 2] = (byte)(valR * iarr + 0.5f);
                        dr[ti + 3] = 255;
                        ti += 4; li++;
                    }
                });
            }
        }

        private static void BoxBlurV(byte[] src, byte[] dst, int w, int h, int r)
        {
            float iarr = 1f / (r + r + 1);
            int stride = w * 4;
            fixed (byte* sBase = src)
            fixed (byte* dBase = dst)
            {
                byte* sp = sBase;
                byte* dp = dBase;
                // 按列块并行，提高缓存命中率
                int strip = 32;
                int strips = (w + strip - 1) / strip;
                Parallel.For(0, strips, sIdx =>
                {
                    int xStart = sIdx * strip;
                    int xEnd = Math.Min(w, xStart + strip);
                    for (int x = xStart; x < xEnd; x++)
                    {
                        int colOff = x * 4;
                        byte* topPtr = sp + colOff;
                        byte* botPtr = sp + (long)(h - 1) * stride + colOff;
                        int fvB = topPtr[0], fvG = topPtr[1], fvR = topPtr[2];
                        int lvB = botPtr[0], lvG = botPtr[1], lvR = botPtr[2];

                        int valB = (r + 1) * fvB;
                        int valG = (r + 1) * fvG;
                        int valR = (r + 1) * fvR;
                        for (int j = 0; j < r; j++)
                        {
                            byte* p = sp + (long)(j < h ? j : h - 1) * stride + colOff;
                            valB += p[0]; valG += p[1]; valR += p[2];
                        }

                        int ri = r < h ? r : h - 1;
                        int li = 0;
                        int end1 = Math.Min(r + 1, h);
                        for (int y = 0; y < end1; y++)
                        {
                            byte* rp = sp + (long)(ri < h ? ri : h - 1) * stride + colOff;
                            valB += rp[0] - fvB; valG += rp[1] - fvG; valR += rp[2] - fvR;
                            byte* d = dp + (long)y * stride + colOff;
                            d[0] = (byte)(valB * iarr + 0.5f);
                            d[1] = (byte)(valG * iarr + 0.5f);
                            d[2] = (byte)(valR * iarr + 0.5f);
                            d[3] = 255;
                            ri++;
                        }
                        int end2 = h - r;
                        for (int y = end1; y < end2; y++)
                        {
                            byte* rp = sp + (long)ri * stride + colOff;
                            byte* lp = sp + (long)li * stride + colOff;
                            valB += rp[0] - lp[0]; valG += rp[1] - lp[1]; valR += rp[2] - lp[2];
                            byte* d = dp + (long)y * stride + colOff;
                            d[0] = (byte)(valB * iarr + 0.5f);
                            d[1] = (byte)(valG * iarr + 0.5f);
                            d[2] = (byte)(valR * iarr + 0.5f);
                            d[3] = 255;
                            ri++; li++;
                        }
                        for (int y = Math.Max(end1, end2); y < h; y++)
                        {
                            byte* lp = sp + (long)(li < h ? li : h - 1) * stride + colOff;
                            valB += lvB - lp[0]; valG += lvG - lp[1]; valR += lvR - lp[2];
                            byte* d = dp + (long)y * stride + colOff;
                            d[0] = (byte)(valB * iarr + 0.5f);
                            d[1] = (byte)(valG * iarr + 0.5f);
                            d[2] = (byte)(valR * iarr + 0.5f);
                            d[3] = 255;
                            li++;
                        }
                    }
                });
            }
        }

        /* ---------------- 液态玻璃核心并行着色器 ---------------- */

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float Smoothstep(float e0, float e1, float x)
        {
            float t = (x - e0) / (e1 - e0);
            if (t <= 0f) return 0f;
            if (t >= 1f) return 1f;
            return t * t * (3f - 2f * t);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float Clamp01(float x) { return x < 0f ? 0f : (x > 1f ? 1f : x); }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float Fract(float x) { return x - (float)Math.Floor(x); }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float Hash21(float px, float py)
        {
            px = Fract(px * 123.34f);
            py = Fract(py * 456.21f);
            float d = px * (px + 45.32f) + py * (py + 45.32f);
            px += d; py += d;
            return Fract(px * py);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float VNoise(float px, float py)
        {
            float ix = (float)Math.Floor(px), iy = (float)Math.Floor(py);
            float fx = px - ix, fy = py - iy;
            fx = fx * fx * (3f - 2f * fx);
            fy = fy * fy * (3f - 2f * fy);
            float a = Hash21(ix, iy);
            float b = Hash21(ix + 1f, iy);
            float c = Hash21(ix, iy + 1f);
            float d = Hash21(ix + 1f, iy + 1f);
            float m1 = a + (b - a) * fx;
            float m2 = c + (d - c) * fx;
            return m1 + (m2 - m1) * fy;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float SdShape(float px, float py, float bx, float by, float r, float n, int nMode)
        {
            float qx = (px < 0f ? -px : px) - bx + r;
            float qy = (py < 0f ? -py : py) - by + r;
            if (qx <= 0f && qy <= 0f) return (qx > qy ? qx : qy) - r;
            float mqx = qx > 0f ? qx : 0f;
            float mqy = qy > 0f ? qy : 0f;
            if (nMode == 2)
            {
                float k2 = (float)Math.Sqrt(mqx * mqx + mqy * mqy);
                float m2 = qx > qy ? qx : qy;
                return (m2 < 0f ? m2 : 0f) + k2 - r;
            }
            float k, gradLen = 1f;
            if (nMode == 4)
            {
                float x2 = mqx * mqx, y2 = mqy * mqy;
                float x4 = x2 * x2, y4 = y2 * y2;
                float s4 = x4 + y4;
                k = (float)Math.Sqrt(Math.Sqrt(s4));
                if (mqx > 1e-5f && mqy > 1e-5f && k > 1e-5f)
                {
                    // 一阶精确欧氏距离校准：|∇k| = sqrt(x^6 + y^6) / k^3，使 iOS 平滑圆角 45° 处高光/折射带与直边 100% 等宽
                    float g6 = x4 * x2 + y4 * y2;
                    float k3 = k * k * k;
                    gradLen = Math.Max(0.80f, Math.Min(1.0f, (float)Math.Sqrt(g6) / k3));
                }
            }
            else
            {
                double sum = (mqx > 0f ? Math.Pow(mqx, n) : 0.0) + (mqy > 0f ? Math.Pow(mqy, n) : 0.0);
                k = sum > 0.0 ? (float)Math.Pow(sum, 1.0 / n) : 0f;
                if (mqx > 1e-5f && mqy > 1e-5f && k > 1e-5f)
                {
                    double gx = Math.Pow(mqx / k, n - 1.0);
                    double gy = Math.Pow(mqy / k, n - 1.0);
                    gradLen = (float)Math.Max(0.75, Math.Min(1.0, Math.Sqrt(gx * gx + gy * gy)));
                }
            }
            float m = qx > qy ? qx : qy;
            float rawD = (m < 0f ? m : 0f) + k - r;
            return (qx > 0f && qy > 0f) ? (rawD / gradLen) : rawD;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float SdEllipse(float px, float py, float ax, float ay)
        {
            float invX = 1f / ax, invY = 1f / ay;
            float u = px * invX, v = py * invY;
            float k1 = (float)Math.Sqrt(u * u + v * v);
            float u2 = u * invX, v2 = v * invY;
            float k2 = (float)Math.Sqrt(u2 * u2 + v2 * v2);
            if (k2 < 1e-6f) return -(ax < ay ? ax : ay);
            return (k1 - 1f) * k1 / k2;
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float SdTriangle(float px, float py, float bx, float by)
        {
            // p0=(0, -by), p1=(-bx, by), p2=(bx, by)
            float p0x = 0f, p0y = -by, p1x = -bx, p1y = by, p2x = bx, p2y = by;
            float e0x = p1x - p0x, e0y = p1y - p0y;
            float e1x = p2x - p1x, e1y = p2y - p1y;
            float e2x = p0x - p2x, e2y = p0y - p2y;
            float v0x = px - p0x, v0y = py - p0y;
            float v1x = px - p1x, v1y = py - p1y;
            float v2x = px - p2x, v2y = py - p2y;

            float t0 = Clamp01((v0x * e0x + v0y * e0y) / Math.Max(e0x * e0x + e0y * e0y, 1e-6f));
            float t1 = Clamp01((v1x * e1x + v1y * e1y) / Math.Max(e1x * e1x + e1y * e1y, 1e-6f));
            float t2 = Clamp01((v2x * e2x + v2y * e2y) / Math.Max(e2x * e2x + e2y * e2y, 1e-6f));

            float pq0x = v0x - e0x * t0, pq0y = v0y - e0y * t0;
            float pq1x = v1x - e1x * t1, pq1y = v1y - e1y * t1;
            float pq2x = v2x - e2x * t2, pq2y = v2y - e2y * t2;

            float s = (e0x * e2y - e0y * e2x) >= 0f ? 1f : -1f;
            float d0x = pq0x * pq0x + pq0y * pq0y, d0y = s * (v0x * e0y - v0y * e0x);
            float d1x = pq1x * pq1x + pq1y * pq1y, d1y = s * (v1x * e1y - v1y * e1x);
            float d2x = pq2x * pq2x + pq2y * pq2y, d2y = s * (v2x * e2y - v2y * e2x);

            float dx = d0x < d1x ? d0x : d1x;
            if (d2x < dx) dx = d2x;
            float dy = d0y < d1y ? d0y : d1y;
            if (d2y < dy) dy = d2y;
            return -(float)Math.Sqrt(dx) * (dy >= 0f ? 1f : -1f);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float SdShapeEx(float px, float py, float bx, float by, float r, float n, int nMode, int shapeMode)
        {
            if (shapeMode == 0) return SdShape(px, py, bx, by, r, n, nMode);
            if (shapeMode == 1) return SdEllipse(px, py, bx, by);
            return SdTriangle(px, py, bx, by);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static void GradShape(float px, float py, float bx, float by, float r, float n, int nMode, int shapeMode, out float gx, out float gy)
        {
            if (shapeMode == 0)
            {
                float qx = (px < 0f ? -px : px) - bx + r;
                float qy = (py < 0f ? -py : py) - by + r;
                float sx = px < 0f ? -1f : 1f;
                float sy = py < 0f ? -1f : 1f;
                if (qx > 0f && qy > 0f)
                {
                    float gqx, gqy;
                    if (nMode == 2) { gqx = qx; gqy = qy; }
                    else if (nMode == 4) { gqx = qx * qx * qx; gqy = qy * qy * qy; }
                    else { float nm1 = Math.Max(n - 1f, 0.01f); gqx = (float)Math.Pow(qx, nm1); gqy = (float)Math.Pow(qy, nm1); }
                    float L = (float)Math.Sqrt(gqx * gqx + gqy * gqy);
                    if (L > 1e-6f) { gx = (gqx / L) * sx; gy = (gqy / L) * sy; }
                    else { gx = 0f; gy = -sy; }
                    return;
                }
                if (qx > 0f) { gx = sx; gy = 0f; return; }
                if (qy > 0f) { gx = 0f; gy = sy; return; }
                if (qx > qy) { gx = sx; gy = 0f; } else { gx = 0f; gy = sy; }
                return;
            }
            if (shapeMode == 1)
            {
                float u = px / (bx * bx), v = py / (by * by);
                float L = (float)Math.Sqrt(u * u + v * v);
                if (L > 1e-6f) { gx = u / L; gy = v / L; } else { gx = 0f; gy = -1f; }
                return;
            }
            const float eps = 0.75f;
            float dx = SdTriangle(px + eps, py, bx, by) - SdTriangle(px - eps, py, bx, by);
            float dy = SdTriangle(px, py + eps, bx, by) - SdTriangle(px, py - eps, bx, by);
            float len = (float)Math.Sqrt(dx * dx + dy * dy);
            if (len > 1e-5f) { gx = dx / len; gy = dy / len; } else { gx = 0f; gy = -1f; }
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static void SampleBilinear(byte* basePtr, int w, int h, float fx, float fy, out float r, out float g, out float b)
        {
            if (fx < 0f) fx = 0f; else if (fx > w - 1) fx = w - 1;
            if (fy < 0f) fy = 0f; else if (fy > h - 1) fy = h - 1;
            int x0 = (int)fx, y0 = (int)fy;
            int x1 = x0 + 1 < w ? x0 + 1 : x0;
            int y1 = y0 + 1 < h ? y0 + 1 : y0;
            float tx = fx - x0, ty = fy - y0;
            float omx = 1f - tx, omy = 1f - ty;
            float w00 = omx * omy, w10 = tx * omy, w01 = omx * ty, w11 = tx * ty;

            int stride = w * 4;
            byte* r0 = basePtr + (long)y0 * stride;
            byte* r1 = basePtr + (long)y1 * stride;
            int o0 = x0 * 4, o1 = x1 * 4;

            b = (r0[o0] * w00 + r0[o1] * w10 + r1[o0] * w01 + r1[o1] * w11) * (1f / 255f);
            g = (r0[o0 + 1] * w00 + r0[o1 + 1] * w10 + r1[o0 + 1] * w01 + r1[o1 + 1] * w11) * (1f / 255f);
            r = (r0[o0 + 2] * w00 + r0[o1 + 2] * w10 + r1[o0 + 2] * w01 + r1[o1 + 2] * w11) * (1f / 255f);
        }

        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        private static float SampleChannel(byte* basePtr, int w, int h, float fx, float fy, int ch)
        {
            if (fx < 0f) fx = 0f; else if (fx > w - 1) fx = w - 1;
            if (fy < 0f) fy = 0f; else if (fy > h - 1) fy = h - 1;
            int x0 = (int)fx, y0 = (int)fy;
            int x1 = x0 + 1 < w ? x0 + 1 : x0;
            int y1 = y0 + 1 < h ? y0 + 1 : y0;
            float tx = fx - x0, ty = fy - y0;
            float omx = 1f - tx, omy = 1f - ty;
            int stride = w * 4;
            byte* r0 = basePtr + (long)y0 * stride;
            byte* r1 = basePtr + (long)y1 * stride;
            int o0 = x0 * 4 + ch, o1 = x1 * 4 + ch;
            return (r0[o0] * (omx * omy) + r0[o1] * (tx * omy) + r1[o0] * (omx * ty) + r1[o1] * (tx * ty)) * (1f / 255f);
        }

        private static void RenderCore(BgraSurface bg, BgraSurface blurSurf, CardSpec c, bool alphaExport, byte[] dstPixels)
        {
            int W = bg.Width, H = bg.Height;
            int bW = blurSurf.Width, bH = blurSurf.Height;
            float blurSx = (float)bW / W, blurSy = (float)bH / H;
            bool blurOn = c.Blur > 0.4f;

            // 不透明模式（动画）：先整块拷贝背景，仅并行重算卡片包围盒内像素！
            if (!alphaExport)
            {
                Buffer.BlockCopy(bg.Pixels, 0, dstPixels, 0, dstPixels.Length);
            }
            if (c.Opacity <= 0.002f || c.W < 2f || c.H < 2f) return;

            float halfW = Math.Max(0.5f, c.W * 0.5f);
            float halfH = Math.Max(0.5f, c.H * 0.5f);
            float minHalf = halfW < halfH ? halfW : halfH;
            float radius = Math.Max(0f, Math.Min(c.R, minHalf));
            float n = (radius > minHalf * 0.995f) ? 2f : Math.Max(1.01f, c.Corner);
            int nMode = Math.Abs(n - 2f) < 0.01f ? 2 : (Math.Abs(n - 4f) < 0.01f ? 4 : 0);
            int shapeMode = c.Shape > 1.5f ? 2 : (c.Shape > 0.5f ? 1 : 0);

            float rot = c.Rot;
            bool hasRot = Math.Abs(rot) > 1e-5f;
            float cr = hasRot ? (float)Math.Cos(rot) : 1f;
            float sr = hasRot ? (float)Math.Sin(rot) : 0f;

            float gAngle = c.GrainAngle;
            bool hasGrain = c.Grain > 0.001f;
            float ca = hasGrain ? (float)Math.Cos(gAngle) : 1f;
            float sa = hasGrain ? (float)Math.Sin(gAngle) : 0f;
            float gsInv = 1f / Math.Max(c.GrainScale, 0.2f);

            float bezelCap = minHalf * 0.55f;
            float bezel = Math.Max(1f, Math.Min(c.Bezel, Math.Max(bezelCap, 1f)));
            float invBezel = 1f / bezel;
            float iorVal = Math.Max(1.05f, Math.Min(2.4f, c.Ior));
            float invIor = 1f / iorVal;
            float iorK = Math.Max(0.25f, Math.Min(2.2f, (iorVal - 1f) / 0.52f));
            float thickK = (c.Thickness / 40f) * iorK;
            float bandW = bezel * 1.45f;
            if (radius > 1f) bandW = Math.Min(bandW, radius * 0.95f);
            bandW = Math.Max(bandW, 0.001f);
            float invBandW = 1f / bandW;
            float maxBend = minHalf * 0.52f;
            float slopeGain = c.EdgeBend * 1.65f * thickK * c.Refract;
            float bendBase = bezel * 1.18f * Math.Min(2.2f, 0.55f + 0.45f * thickK * c.Refract);
            float magK = c.Mag * thickK;
            float satBoost = (blurOn ? 1.12f : 1.05f) * (1f - Clamp01(c.Desaturate));
            float brightGain = (blurOn ? 1.012f : 1.005f) * (1f - Clamp01(c.BgDarken) * 0.62f);
            float brightBias = blurOn ? 0.004f : 0f;
            float bgLighten = Clamp01(c.BgLighten) * 0.55f;
            bool hasBgLighten = bgLighten > 0.001f;

            float depth = Clamp01(c.DispDepth);
            float reachPx = 6f + (Math.Max(bandW * 3.4f, 12f) - 6f) * depth;
            float splitPx = Math.Min(c.Dispersion * (7f + 15f * depth) * thickK, minHalf * 0.45f);
            float edgeMax = Math.Max(Math.Max(bandW, reachPx), Math.Max(bezel * 1.35f, 2.7f));
            float invLensBezel = 1f / (bezel * 1.35f);

            float shadLim = 48f + Math.Abs(c.ShadowY);
            bool hasShadow = c.Shadow > 0.002f;

            // 有色玻璃物理滤色预计算（纯白时 tintColored=0 走原乳白快路径，彩色/烟熏时启用 Beer-Lambert 透射滤色 + 散射体色）
            float tMax = Math.Max(c.TintR, Math.Max(c.TintG, c.TintB));
            float tMin = Math.Min(c.TintR, Math.Min(c.TintG, c.TintB));
            float tintColored = Clamp01(((tMax - tMin) + (1f - tMax)) * 1.4f);
            bool hasColorTint = tintColored > 0.001f && c.Tint > 0.001f;
            float tintTransAmt = Clamp01(c.Tint * 1.15f) * 0.92f;
            float tintBodyAmt = Clamp01(c.Tint * 0.72f) * 0.85f;
            float filtR = 1f + (c.TintR - 1f) * tintTransAmt;
            float filtG = 1f + (c.TintG - 1f) * tintTransAmt;
            float filtB = 1f + (c.TintB - 1f) * tintTransAmt;

            // 计算卡片有效绘制包围盒（含阴影和旋转）
            float pad = (hasShadow ? shadLim : 3f) + (hasRot ? ((float)Math.Sqrt(c.W * c.W + c.H * c.H) - Math.Min(c.W, c.H)) * 0.5f : 0f);
            int y0 = Math.Max(0, (int)Math.Floor(c.Y - halfH - pad));
            int y1 = Math.Min(H, (int)Math.Ceiling(c.Y + halfH + pad));
            int x0 = Math.Max(0, (int)Math.Floor(c.X - halfW - pad));
            int x1 = Math.Min(W, (int)Math.Ceiling(c.X + halfW + pad));
            if (x1 <= x0 || y1 <= y0) return;

            int stride = W * 4;
            fixed (byte* sharpBase = bg.Pixels)
            fixed (byte* blurBase = blurSurf.Pixels)
            fixed (byte* dstBase = dstPixels)
            {
                byte* sp = sharpBase;
                byte* bp = blurBase;
                byte* dp = dstBase;

                Parallel.For(y0, y1, y =>
                {
                    float fy = y + 0.5f;
                    float pyScr = fy - c.Y;
                    float edgeDistY = fy < H - fy ? fy : H - fy;
                    byte* dstRow = dp + (long)y * stride;
                    byte* bgRow = sp + (long)y * stride;

                    for (int x = x0; x < x1; x++)
                    {
                        float fx = x + 0.5f;
                        float pxScr = fx - c.X;
                        float px = pxScr, py = pyScr;
                        if (hasRot)
                        {
                            px = pxScr * cr + pyScr * sr;
                            py = -pxScr * sr + pyScr * cr;
                        }

                        float sd = SdShapeEx(px, py, halfW, halfH, radius, n, nMode, shapeMode);

                        /* ---- 外侧：纯投影 ---- */
                        if (sd > 0.75f)
                        {
                            if (!hasShadow || sd > shadLim) continue;
                            float sdd = SdShapeEx(px, py - c.ShadowY, halfW, halfH, radius, n, nMode, shapeMode);
                            float d = sdd > 0f ? sdd : 0f;
                            float d2 = d * d;
                            float tight = (float)Math.Exp(-d2 * (1f / 72f));
                            float soft = (float)Math.Exp(-d2 * (1f / 392f));
                            float a = c.Shadow * (soft * 0.45f + tight * 0.42f) * c.Opacity;
                            float edgeDistX = fx < W - fx ? fx : W - fx;
                            float edgeDist = edgeDistX < edgeDistY ? edgeDistX : edgeDistY;
                            a *= Smoothstep(0f, 24f, edgeDist);
                            if (a < 0.002f) continue;

                            int off = x * 4;
                            if (alphaExport)
                            {
                                dstRow[off] = 9;      // B = 0.035 * 255
                                dstRow[off + 1] = 4;  // G = 0.016 * 255
                                dstRow[off + 2] = 3;  // R = 0.012 * 255
                                dstRow[off + 3] = (byte)(Clamp01(a) * 255f + 0.5f);
                            }
                            else
                            {
                                float oma = 1f - a;
                                dstRow[off]     = (byte)(bgRow[off] * oma + 9f * a + 0.5f);
                                dstRow[off + 1] = (byte)(bgRow[off + 1] * oma + 4f * a + 0.5f);
                                dstRow[off + 2] = (byte)(bgRow[off + 2] * oma + 3f * a + 0.5f);
                                dstRow[off + 3] = 255;
                            }
                            continue;
                        }

                        /* ---- 玻璃主体 ---- */
                        float dist = sd < 0f ? -sd : 0f;
                        float colR, colG, colB;

                        if (dist >= edgeMax)
                        {
                            /* 快路径：平坦中心区（单次采样、零法线、零 pow） */
                            float sx = fx - pxScr * magK;
                            float sy = fy - pyScr * magK;
                            if (blurOn)
                                SampleBilinear(bp, bW, bH, sx * blurSx - 0.5f, sy * blurSy - 0.5f, out colR, out colG, out colB);
                            else
                                SampleBilinear(sp, W, H, sx - 0.5f, sy - 0.5f, out colR, out colG, out colB);

                            float lum = colR * 0.2126f + colG * 0.7152f + colB * 0.0722f;
                            colR = (lum + (colR - lum) * satBoost) * brightGain + brightBias;
                            colG = (lum + (colG - lum) * satBoost) * brightGain + brightBias;
                            colB = (lum + (colB - lum) * satBoost) * brightGain + brightBias;
                            if (hasBgLighten)
                            {
                                colR += (1f - colR) * bgLighten;
                                colG += (1f - colG) * bgLighten;
                                colB += (1f - colB) * bgLighten;
                            }
                            float tk = 0.40f + 0.95f * lum;
                            float wR = colR + (c.TintR * tk - colR) * c.Tint;
                            float wG = colG + (c.TintG * tk - colG) * c.Tint;
                            float wB = colB + (c.TintB * tk - colB) * c.Tint;
                            if (hasColorTint)
                            {
                                float bk = 0.35f + 0.55f * lum;
                                float tR = colR * filtR; tR += (c.TintR * bk - tR) * tintBodyAmt;
                                float tG = colG * filtG; tG += (c.TintG * bk - tG) * tintBodyAmt;
                                float tB = colB * filtB; tB += (c.TintB * bk - tB) * tintBodyAmt;
                                colR = wR + (tR - wR) * tintColored;
                                colG = wG + (tG - wG) * tintColored;
                                colB = wB + (tB - wB) * tintColored;
                            }
                            else { colR = wR; colG = wG; colB = wB; }
                        }
                        else
                        {
                            float t = Clamp01(dist * invBezel);
                            float gx, gy;
                            GradShape(px, py, halfW, halfH, radius, n, nMode, shapeMode, out gx, out gy);
                            float gScrX = gx, gScrY = gy;
                            if (hasRot)
                            {
                                gScrX = gx * cr - gy * sr;
                                gScrY = gx * sr + gy * cr;
                            }

                            float band = 1f - Smoothstep(0f, 1f, t);
                            float ur = Clamp01(dist * invBandW);
                            float oneMinusUr = 1f - ur;
                            // Apple iOS 26 Convex Squircle 凸面高度剖面 + Snell 物理折光（平滑单调、消除边缘镜像折返伪影）
                            float v2 = oneMinusUr * oneMinusUr;
                            float v4 = v2 * v2;
                            float h = (float)Math.Pow(Math.Max(1e-4f, 1f - v4), 0.25f);
                            float h3 = h * h * h;
                            float slope = oneMinusUr > 0f
                                ? (float)Math.Pow(oneMinusUr, 1.15f + c.EdgeAngle) / (h3 + 0.28f)
                                : 0f;
                            float tanI = slope * slopeGain;
                            float sinI = tanI / (float)Math.Sqrt(1f + tanI * tanI);
                            float sinT = sinI * invIor;
                            float cosT = (float)Math.Sqrt(Math.Max(0.04f, 1f - sinT * sinT));
                            float bendPx = bendBase * ((sinI - sinT) / cosT);
                            if (bendPx > maxBend) bendPx = maxBend;

                            float offPxX = -gScrX * bendPx - pxScr * magK;
                            float offPxY = -gScrY * bendPx - pyScr * magK;
                            float sx = fx + offPxX;
                            float sy = fy + offPxY;

                            float dispSlope = 0.35f + 0.65f * (slope < 1.5f ? slope : 1.5f);
                            float dispPx = splitPx * (1f - Smoothstep(reachPx * 0.22f, reachPx, dist)) * dispSlope;
                            bool hasDisp = dispPx > 0.05f;
                            float dX = -gScrX * dispPx;
                            float dY = -gScrY * dispPx;

                            if (blurOn)
                            {
                                if (hasDisp)
                                {
                                    colR = SampleChannel(bp, bW, bH, (sx + dX) * blurSx - 0.5f, (sy + dY) * blurSy - 0.5f, 2);
                                    colG = SampleChannel(bp, bW, bH, sx * blurSx - 0.5f, sy * blurSy - 0.5f, 1);
                                    colB = SampleChannel(bp, bW, bH, (sx - dX) * blurSx - 0.5f, (sy - dY) * blurSy - 0.5f, 0);
                                }
                                else
                                {
                                    SampleBilinear(bp, bW, bH, sx * blurSx - 0.5f, sy * blurSy - 0.5f, out colR, out colG, out colB);
                                }

                                float lt = Clamp01(dist * invLensBezel);
                                if (lt < 0.999f)
                                {
                                    float lensBand = (float)Math.Pow(1f - lt, 0.9f) * 0.85f;
                                    float lx = fx - gScrX * bendPx * 1.35f - pxScr * magK;
                                    float ly = fy - gScrY * bendPx * 1.35f - pyScr * magK;
                                    float shR, shG, shB;
                                    if (hasDisp)
                                    {
                                        shR = SampleChannel(sp, W, H, lx + dX - 0.5f, ly + dY - 0.5f, 2);
                                        shG = SampleChannel(sp, W, H, lx - 0.5f, ly - 0.5f, 1);
                                        shB = SampleChannel(sp, W, H, lx - dX - 0.5f, ly - dY - 0.5f, 0);
                                    }
                                    else
                                    {
                                        SampleBilinear(sp, W, H, lx - 0.5f, ly - 0.5f, out shR, out shG, out shB);
                                    }
                                    colR += (shR - colR) * lensBand;
                                    colG += (shG - colG) * lensBand;
                                    colB += (shB - colB) * lensBand;
                                }
                            }
                            else
                            {
                                if (hasDisp)
                                {
                                    colR = SampleChannel(sp, W, H, sx + dX - 0.5f, sy + dY - 0.5f, 2);
                                    colG = SampleChannel(sp, W, H, sx - 0.5f, sy - 0.5f, 1);
                                    colB = SampleChannel(sp, W, H, sx - dX - 0.5f, sy - dY - 0.5f, 0);
                                }
                                else
                                {
                                    SampleBilinear(sp, W, H, sx - 0.5f, sy - 0.5f, out colR, out colG, out colB);
                                }
                            }

                            float lum = colR * 0.2126f + colG * 0.7152f + colB * 0.0722f;
                            colR = (lum + (colR - lum) * satBoost) * brightGain + brightBias;
                            colG = (lum + (colG - lum) * satBoost) * brightGain + brightBias;
                            colB = (lum + (colB - lum) * satBoost) * brightGain + brightBias;
                            if (hasBgLighten)
                            {
                                colR += (1f - colR) * bgLighten;
                                colG += (1f - colG) * bgLighten;
                                colB += (1f - colB) * bgLighten;
                            }
                            float tk = 0.40f + 0.95f * lum;
                            float wR = colR + (c.TintR * tk - colR) * c.Tint;
                            float wG = colG + (c.TintG * tk - colG) * c.Tint;
                            float wB = colB + (c.TintB * tk - colB) * c.Tint;
                            if (hasColorTint)
                            {
                                float bk = 0.35f + 0.55f * lum;
                                float tR = colR * filtR; tR += (c.TintR * bk - tR) * tintBodyAmt;
                                float tG = colG * filtG; tG += (c.TintG * bk - tG) * tintBodyAmt;
                                float tB = colB * filtB; tB += (c.TintB * bk - tB) * tintBodyAmt;
                                colR = wR + (tR - wR) * tintColored;
                                colG = wG + (tG - wG) * tintColored;
                                colB = wB + (tB - wB) * tintColored;
                            }
                            else { colR = wR; colG = wG; colB = wB; }

                            if (band > 0.001f)
                            {
                                // 柔和内壁厚感（大幅降低默认脏灰感，仅在「玻璃砖」等高 Inner 材质下显著）
                                float gyPos = gScrY > 0f ? (gScrY < 1f ? gScrY : 1f) : 0f;
                                float innerDark = band * (0.25f + 0.75f * gyPos);
                                float darkK = 1f - c.Inner * 0.14f * innerDark;
                                colR *= darkK; colG *= darkK; colB *= darkK;

                                // iOS 26 标志性双峰菲涅尔高光：受光侧主高光 + 对角全反射次亮边 + 360° 纤细外廓高光
                                float ndl = gScrX * c.LightX + gScrY * c.LightY;
                                float litS = ndl > 0f ? (float)Math.Pow(ndl, 1.55f) : 0f;
                                float litOpp = ndl < 0f ? (float)Math.Pow(-ndl, 2.20f) : 0f;
                                float fres = (float)Math.Pow(band, c.GlowWidth);

                                float add = fres * c.Spec * (0.04f + 0.52f * litS + 0.24f * litOpp);
                                colR += add; colG += add; colB += add;

                                // 最外缘 1.5px 纤细 360° 液态玻璃亮廓
                                if (dist < 1.65f)
                                {
                                    float rim = (1f - Smoothstep(0f, 1.60f, dist)) * c.Spec * (0.12f + 0.68f * litS + 0.34f * litOpp);
                                    colR += rim; colG += rim; colB += rim;
                                }
                                // 顶部极细受光倒角反光
                                if (dist < 2.8f && gScrY < 0f)
                                {
                                    float topRim = (1f - Smoothstep(0f, 2.75f, dist)) * (-gScrY) * c.Spec * 0.16f;
                                    colR += topRim; colG += topRim; colB += topRim;
                                }
                            }
                        }

                        if (hasGrain)
                        {
                            float rpx = ca * px - sa * py;
                            float rpy = sa * px + ca * py;
                            float gpx = rpx * 0.140f * gsInv;
                            float gpy = rpy * 0.075f * gsInv;
                            float gr = (VNoise(gpx, gpy) * 0.62f + VNoise(gpx * 2.35f + 7.3f, gpy * 2.35f + 7.3f) * 0.38f - 0.5f) * 0.15f * c.Grain;
                            colR += gr; colG += gr; colB += gr;
                        }

                        colR = Clamp01(colR); colG = Clamp01(colG); colB = Clamp01(colB);
                        float bodyA = (1f - Smoothstep(-0.75f, 0.75f, sd)) * c.Opacity;
                        int outOff = x * 4;

                        if (alphaExport)
                        {
                            if (bodyA >= 0.999f)
                            {
                                dstRow[outOff]     = (byte)(colB * 255f + 0.5f);
                                dstRow[outOff + 1] = (byte)(colG * 255f + 0.5f);
                                dstRow[outOff + 2] = (byte)(colR * 255f + 0.5f);
                                dstRow[outOff + 3] = 255;
                            }
                            else
                            {
                                float shadA = 0f;
                                if (hasShadow)
                                {
                                    float sdd = SdShapeEx(px, py - c.ShadowY, halfW, halfH, radius, n, nMode, shapeMode);
                                    float d = sdd > 0f ? sdd : 0f;
                                    float d2 = d * d;
                                    shadA = c.Shadow * ((float)Math.Exp(-d2 * (1f / 392f)) * 0.45f + (float)Math.Exp(-d2 * (1f / 72f)) * 0.42f);
                                    float edgeDistX = fx < W - fx ? fx : W - fx;
                                    float edgeDist = edgeDistX < edgeDistY ? edgeDistX : edgeDistY;
                                    shadA *= Smoothstep(0f, 24f, edgeDist);
                                    if (shadA < 0.002f) shadA = 0f;
                                }
                                float outA = bodyA + shadA * (1f - bodyA);
                                if (outA <= 0.001f) continue;
                                float sw = shadA * (1f - bodyA);
                                float invA = 1f / outA;
                                float rOut = (colR * bodyA + 0.012f * sw) * invA;
                                float gOut = (colG * bodyA + 0.016f * sw) * invA;
                                float bOut = (colB * bodyA + 0.035f * sw) * invA;
                                dstRow[outOff]     = (byte)(Clamp01(bOut) * 255f + 0.5f);
                                dstRow[outOff + 1] = (byte)(Clamp01(gOut) * 255f + 0.5f);
                                dstRow[outOff + 2] = (byte)(Clamp01(rOut) * 255f + 0.5f);
                                dstRow[outOff + 3] = (byte)(Clamp01(outA) * 255f + 0.5f);
                            }
                        }
                        else
                        {
                            float oma = 1f - bodyA;
                            dstRow[outOff]     = (byte)(bgRow[outOff] * oma + colB * 255f * bodyA + 0.5f);
                            dstRow[outOff + 1] = (byte)(bgRow[outOff + 1] * oma + colG * 255f * bodyA + 0.5f);
                            dstRow[outOff + 2] = (byte)(bgRow[outOff + 2] * oma + colR * 255f * bodyA + 0.5f);
                            dstRow[outOff + 3] = 255;
                        }
                    }
                });
            }
        }
    }
}
