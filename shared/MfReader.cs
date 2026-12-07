using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

namespace LiquidGlass.Media
{
    /* 极简 Media Foundation SourceReader 封装：H.264 MP4 → 自上而下 BGRA32 帧。
       只依赖系统自带的 mfplat / mfreadwrite，零外部依赖，用于读取 PowerPoint 原生导出的无玻璃过渡底图视频。 */
    internal static class MfReadApi
    {
        public const int MF_SOURCE_READER_FIRST_VIDEO_STREAM = unchecked((int)0xFFFFFFFC);
        public const int MF_SOURCE_READERF_ENDOFSTREAM = 0x00000002;
        public const int MF_SOURCE_READERF_CURRENTMEDIATYPECHANGED = 0x00000020;

        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFCreateAttributes(out IMFAttributes ppMFAttributes, int cInitialSize);
        [DllImport("mfreadwrite.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        public static extern int MFCreateSourceReaderFromURL(string pwszURL, IMFAttributes pAttributes, out IMFSourceReader ppSourceReader);

        public static Guid MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING = new Guid("fb394f3d-ccf1-42ee-bbb3-f9b845d5681d");
        public static Guid MF_MT_DEFAULT_STRIDE = new Guid("644b4e48-1e02-4516-b0eb-c01ca9d49ac6");
        public static Guid MF_MT_FRAME_SIZE = new Guid("1652c33d-d6b2-4012-b834-72030849a37d");
        public static Guid MF_MT_MAJOR_TYPE = new Guid("48eba18e-f8c9-4687-bf11-0a74c9f96a8f");
        public static Guid MF_MT_SUBTYPE = new Guid("f7e34c9a-42e8-4714-b74b-cb29d72c35e5");

        public static Guid MFMediaType_Video = new Guid("73646976-0000-0010-8000-00AA00389B71");
        public static Guid MFVideoFormat_RGB32 = new Guid("00000016-0000-0010-8000-00AA00389B71");
    }

    /* 槽位顺序严格对应 Windows SDK mfobjects.h / mfreadwrite.h */
    [ComImport, Guid("2cd2d921-c447-44a7-a13c-4adabfc247e3"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFAttributes
    {
        void _a00(); void _a01(); void _a02(); void _a03();
        [PreserveSig] int GetUINT32([In] ref Guid key, out int value);                  /* 4 */
        [PreserveSig] int GetUINT64([In] ref Guid key, out long value);                 /* 5 */
        void _a06(); void _a07(); void _a08(); void _a09(); void _a10();
        void _a11(); void _a12(); void _a13(); void _a14(); void _a15();
        void _a16(); void _a17();
        [PreserveSig] int SetUINT32([In] ref Guid key, int value);                      /* 18 */
        [PreserveSig] int SetUINT64([In] ref Guid key, long value);                     /* 19 */
        void _a20();
        [PreserveSig] int SetGUID([In] ref Guid key, [In] ref Guid value);              /* 21 */
        void _a22(); void _a23(); void _a24(); void _a25(); void _a26();
        void _a27(); void _a28(); void _a29();
    }

    [ComImport, Guid("44AE0FA8-EA31-4109-8D2E-4CAE4997C555"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFMediaTypeEx
    {
        void _a00(); void _a01(); void _a02(); void _a03();
        [PreserveSig] int GetUINT32([In] ref Guid key, out int value);                  /* 4 */
        [PreserveSig] int GetUINT64([In] ref Guid key, out long value);                 /* 5 */
        void _a06(); void _a07(); void _a08(); void _a09(); void _a10();
        void _a11(); void _a12(); void _a13(); void _a14(); void _a15();
        void _a16(); void _a17();
        [PreserveSig] int SetUINT32([In] ref Guid key, int value);                      /* 18 */
        [PreserveSig] int SetUINT64([In] ref Guid key, long value);                     /* 19 */
        void _a20();
        [PreserveSig] int SetGUID([In] ref Guid key, [In] ref Guid value);              /* 21 */
        void _a22(); void _a23(); void _a24(); void _a25(); void _a26();
        void _a27(); void _a28(); void _a29();
        [PreserveSig] int GetMajorType(out Guid major);                                 /* 30 */
        void _t31(); void _t32(); void _t33(); void _t34();
    }

    [ComImport, Guid("70ae66f2-c809-4e4f-8915-bdcb406b7993"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFSourceReader
    {
        [PreserveSig] int GetStreamSelection(int dwStreamIndex, out bool pfSelected);   /* 0 */
        [PreserveSig] int SetStreamSelection(int dwStreamIndex, bool fSelected);        /* 1 */
        [PreserveSig] int GetNativeMediaType(int dwStreamIndex, int dwMediaTypeIndex, out IMFMediaTypeEx ppMediaType); /* 2 */
        [PreserveSig] int GetCurrentMediaType(int dwStreamIndex, out IMFMediaTypeEx ppMediaType); /* 3 */
        [PreserveSig] int SetCurrentMediaType(int dwStreamIndex, IntPtr pdwReserved, IMFMediaType ppMediaType); /* 4 */
        [PreserveSig] int SetCurrentPosition([In] ref Guid guidTimeFormat, IntPtr varPosition); /* 5 */
        [PreserveSig] int ReadSample(int dwStreamIndex, int dwControlFlags, out int pdwActualStreamIndex, out int pdwStreamFlags, out long pllTimestamp, out IMFSample ppSample); /* 6 */
        [PreserveSig] int Flush(int dwStreamIndex);                                     /* 7 */
        [PreserveSig] int GetServiceForStream(int dwStreamIndex, [In] ref Guid guidService, [In] ref Guid riid, out IntPtr ppvObject); /* 8 */
        [PreserveSig] int GetPresentationAttribute(int dwStreamIndex, [In] ref Guid guidAttribute, IntPtr pvarAttribute); /* 9 */
    }

    /// <summary>流式读取 H.264 MP4 的每一帧为自上而下 BGRA32（Alpha 恒为 255）。</summary>
    internal sealed class Mp4Reader : IDisposable
    {
        private IMFSourceReader _reader;
        private int _displayW;
        private int _displayH;
        private int _codedW;
        private int _codedH;
        private int _defaultStride;
        private bool _disposed;

        public int Width { get { return _displayW; } }
        public int Height { get { return _displayH; } }

        public Mp4Reader(string path)
        {
            IMFAttributes attrs = null;
            IMFMediaType outType = null;
            try
            {
                Mf.EnsureStartup(true);
                Mf.Check(MfReadApi.MFCreateAttributes(out attrs, 1), "MFCreateAttributes");
                Mf.Check(attrs.SetUINT32(ref MfReadApi.MF_SOURCE_READER_ENABLE_VIDEO_PROCESSING, 1), "EnableVideoProcessing");
                Mf.Check(MfReadApi.MFCreateSourceReaderFromURL(path, attrs, out _reader), "MFCreateSourceReaderFromURL");

                Mf.Check(Mf.MFCreateMediaType(out outType), "MFCreateMediaType");
                Guid major = MfReadApi.MFMediaType_Video;
                Guid sub = MfReadApi.MFVideoFormat_RGB32;
                Mf.Check(outType.SetGUID(ref MfReadApi.MF_MT_MAJOR_TYPE, ref major), "reader major");
                Mf.Check(outType.SetGUID(ref MfReadApi.MF_MT_SUBTYPE, ref sub), "reader subtype");
                Mf.Check(_reader.SetCurrentMediaType(MfReadApi.MF_SOURCE_READER_FIRST_VIDEO_STREAM, IntPtr.Zero, outType), "SetCurrentMediaType");

                RefreshFormat(initial: true);
            }
            catch
            {
                Dispose();
                throw;
            }
            finally
            {
                Mf.SafeRelease(outType);
                Mf.SafeRelease(attrs);
            }
        }

        private void RefreshFormat(bool initial)
        {
            IMFMediaTypeEx cur = null;
            try
            {
                Mf.Check(_reader.GetCurrentMediaType(MfReadApi.MF_SOURCE_READER_FIRST_VIDEO_STREAM, out cur), "GetCurrentMediaType");
                long sz;
                Mf.Check(cur.GetUINT64(ref MfReadApi.MF_MT_FRAME_SIZE, out sz), "GetFrameSize");
                _codedW = (int)(sz >> 32);
                _codedH = (int)(sz & 0xFFFFFFFF);
                if (initial)
                {
                    _displayW = _codedW;
                    _displayH = _codedH;
                }
                else
                {
                    if (_displayW <= 0 || _codedW < _displayW) _displayW = _codedW;
                    if (_displayH <= 0 || _codedH < _displayH) _displayH = _codedH;
                }
                int stride;
                if (cur.GetUINT32(ref MfReadApi.MF_MT_DEFAULT_STRIDE, out stride) >= 0 && stride != 0)
                    _defaultStride = stride;
                else
                    _defaultStride = _codedW * 4;
            }
            finally
            {
                Mf.SafeRelease(cur);
            }
        }

        /// <summary>
        /// 读取下一帧到指定自上而下 BGRA32 缓冲（长度为 Width * Height * 4），返回 false 表示到达流尾。
        /// </summary>
        public bool ReadNextFrame(byte[] dstBgra, out long timestamp100ns)
        {
            timestamp100ns = 0;
            if (_disposed || _reader == null) return false;

            while (true)
            {
                int actualIdx, flags;
                long ts;
                IMFSample sample;
                Mf.Check(_reader.ReadSample(MfReadApi.MF_SOURCE_READER_FIRST_VIDEO_STREAM, 0,
                    out actualIdx, out flags, out ts, out sample), "ReadSample");

                if ((flags & MfReadApi.MF_SOURCE_READERF_CURRENTMEDIATYPECHANGED) != 0)
                    RefreshFormat(initial: false);

                if ((flags & MfReadApi.MF_SOURCE_READERF_ENDOFSTREAM) != 0)
                {
                    Mf.SafeRelease(sample);
                    return false;
                }
                if (sample == null) continue;

                IMFMediaBuffer buf = null;
                try
                {
                    Mf.Check(sample.ConvertToContiguousBuffer(out buf), "ConvertToContiguousBuffer");
                    IntPtr ptr;
                    int maxLen, curLen;
                    Mf.Check(buf.Lock(out ptr, out maxLen, out curLen), "Lock");
                    try
                    {
                        CopyRgb32ToTopDownBgra(ptr, curLen, dstBgra);
                    }
                    finally
                    {
                        buf.Unlock();
                    }
                    timestamp100ns = ts;
                    return true;
                }
                finally
                {
                    Mf.SafeRelease(buf);
                    Mf.SafeRelease(sample);
                }
            }
        }

        private unsafe void CopyRgb32ToTopDownBgra(IntPtr srcPtr, int curLen, byte[] dst)
        {
            if (dst == null || _displayW <= 0 || _displayH <= 0 || _codedW <= 0 || _codedH <= 0) return;
            int rowBytes = _displayW * 4;
            int maxDstRows = dst.Length / rowBytes;
            int copyH = Math.Min(_displayH, Math.Min(_codedH, maxDstRows));
            if (copyH <= 0) return;

            int absStride = Math.Max(_codedW * 4, Math.Abs(_defaultStride));
            bool bottomUp = _defaultStride < 0;

            fixed (byte* pDstBase = dst)
            {
                byte* pSrcBase = (byte*)srcPtr.ToPointer();
                for (int y = 0; y < copyH; y++)
                {
                    int srcY = bottomUp ? (_codedH - 1 - y) : y;
                    if (srcY < 0 || srcY >= _codedH) continue;
                    long srcOff = (long)srcY * absStride;
                    if (srcOff < 0 || srcOff + rowBytes > curLen) break;
                    long dstOff = (long)y * rowBytes;
                    if (dstOff + rowBytes > dst.Length) break;

                    byte* s = pSrcBase + srcOff;
                    byte* d = pDstBase + dstOff;
                    for (int x = 0; x < rowBytes; x += 4)
                    {
                        d[x] = s[x];
                        d[x + 1] = s[x + 1];
                        d[x + 2] = s[x + 2];
                        d[x + 3] = 255;
                    }
                }
            }
        }

        /// <summary>
        /// 快速扫描整段 MP4，返回总帧数、每帧时间戳，以及通过低开销抽样检测出的“画面真实活动起止帧区间 [ActiveStart, ActiveEnd]”。
        /// 用于精确剔除 PowerPoint CreateVideo 开头/结尾附带的静止垫帧，让液态玻璃的平滑时间轴与底图 0 误差同步。
        /// </summary>
        public static void ProbeActiveRange(string mp4Path, out int width, out int height,
            out int totalFrames, out int activeStart, out int activeEnd, out List<long> timestamps)
        {
            timestamps = new List<long>();
            totalFrames = 0;
            activeStart = 0;
            activeEnd = 0;

            var signatures = new List<byte[]>();
            using (var r = new Mp4Reader(mp4Path))
            {
                width = r.Width;
                height = r.Height;
                byte[] buf = new byte[width * height * 4];
                int stepX = Math.Max(1, width / 24);
                int stepY = Math.Max(1, height / 16);
                long ts;
                while (r.ReadNextFrame(buf, out ts))
                {
                    if (r.Width != width || r.Height != height)
                    {
                        width = r.Width;
                        height = r.Height;
                        int needBytes = width * height * 4;
                        if (buf.Length < needBytes) buf = new byte[needBytes];
                        stepX = Math.Max(1, width / 24);
                        stepY = Math.Max(1, height / 16);
                    }
                    timestamps.Add(ts);
                    // 提取 24x16 稀疏网格 RGB 签名（约 1KB/帧），极速且抗压缩噪点
                    var sig = new List<byte>(24 * 16 * 3);
                    for (int y = stepY / 2; y < height; y += stepY)
                    {
                        int row = y * width * 4;
                        for (int x = stepX / 2; x < width; x += stepX)
                        {
                            int off = row + x * 4;
                            sig.Add(buf[off]);
                            sig.Add(buf[off + 1]);
                            sig.Add(buf[off + 2]);
                        }
                    }
                    signatures.Add(sig.ToArray());
                    totalFrames++;
                }
            }

            if (totalFrames <= 1)
            {
                activeStart = 0;
                activeEnd = Math.Max(0, totalFrames - 1);
                return;
            }

            byte[] firstSig = signatures[0];
            byte[] lastSig = signatures[totalFrames - 1];

            // 找第一帧与首帧明显不同之处的前一帧作为起点
            int firstDiff = -1;
            for (int i = 1; i < totalFrames; i++)
            {
                if (SigDiffers(firstSig, signatures[i]))
                {
                    firstDiff = i;
                    break;
                }
            }
            if (firstDiff < 0)
            {
                // 全程底图无变化
                activeStart = 0;
                activeEnd = totalFrames - 1;
                return;
            }
            activeStart = Math.Max(0, firstDiff - 1);

            // 找最后一帧与尾帧明显不同之处的后一帧作为终点
            int lastDiff = -1;
            for (int i = totalFrames - 2; i >= activeStart; i--)
            {
                if (SigDiffers(lastSig, signatures[i]))
                {
                    lastDiff = i;
                    break;
                }
            }
            activeEnd = lastDiff >= 0 ? Math.Min(totalFrames - 1, lastDiff + 1) : totalFrames - 1;
            if (activeEnd <= activeStart)
            {
                activeStart = 0;
                activeEnd = totalFrames - 1;
            }
        }

        private static bool SigDiffers(byte[] a, byte[] b)
        {
            if (a == null || b == null || a.Length != b.Length) return true;
            int maxDiff = 0;
            long sumDiff = 0;
            for (int i = 0; i < a.Length; i++)
            {
                int d = a[i] - b[i];
                if (d < 0) d = -d;
                if (d > maxDiff) maxDiff = d;
                sumDiff += d;
            }
            double avg = (double)sumDiff / Math.Max(1, a.Length);
            // 抗 H.264 轻微块噪：要求局部差异 > 6 或均值差异 > 0.8
            return maxDiff > 6 || avg > 0.8;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Mf.SafeRelease(_reader);
            _reader = null;
        }
    }
}
