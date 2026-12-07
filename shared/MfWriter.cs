using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;

namespace LiquidGlass.Media
{
    /* 极简 Media Foundation SinkWriter 封装：RGB32 输入 → H.264 MP4。
       只依赖系统自带的 mfplat / mfreadwrite，不装 ffmpeg。 */
    internal static class Mf
    {
        public const int MF_VERSION = 0x00020070;

        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFStartup(int version, int dwFlags);
        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFShutdown();
        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFCreateMediaType(out IMFMediaType ppMFType);
        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFCreateMemoryBuffer(int cbMaxLength, out IMFMediaBuffer ppBuffer);
        [DllImport("mfplat.dll", ExactSpelling = true)]
        public static extern int MFCreateSample(out IMFSample ppIMFSample);
        [DllImport("mfreadwrite.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        public static extern int MFCreateSinkWriterFromURL(string pwszOutputURL, IntPtr pByteStream,
                                                           IntPtr pAttributes, out IMFSinkWriter ppSinkWriter);

        public static Guid MF_MT_MAJOR_TYPE = new Guid("48eba18e-f8c9-4687-bf11-0a74c9f96a8f");
        public static Guid MF_MT_SUBTYPE = new Guid("f7e34c9a-42e8-4714-b74b-cb29d72c35e5");
        public static Guid MF_MT_AVG_BITRATE = new Guid("20332624-fb0d-4d9e-bd0d-cbf6786c102e");
        public static Guid MF_MT_FRAME_SIZE = new Guid("1652c33d-d6b2-4012-b834-72030849a37d");
        public static Guid MF_MT_FRAME_RATE = new Guid("c459a2e8-3d2c-4e44-b132-fee5156c7bb0");
        public static Guid MF_MT_PIXEL_ASPECT_RATIO = new Guid("c6376a1e-8d0a-4027-be45-6d9a0ad39bb6");
        public static Guid MF_MT_INTERLACE_MODE = new Guid("e2724bb8-e676-4806-b4b2-a8d6efb44ccd");
        public static Guid MF_MT_ALL_SAMPLES_INDEPENDENT = new Guid("c9173739-5e56-461c-b713-46fb995cb95f");

        public static Guid MFMediaType_Video = new Guid("73646976-0000-0010-8000-00AA00389B71");
        public static Guid MFVideoFormat_H264 = new Guid("34363248-0000-0010-8000-00AA00389B71");
        public static Guid MFVideoFormat_RGB32 = new Guid("00000016-0000-0010-8000-00AA00389B71");

        private static readonly object StartupGate = new object();
        private static bool _ready;

        /// <summary>MFStartup 是进程级的，只做一次；不做 MFShutdown（别把别人的解码器关掉）。</summary>
        internal const int MF_E_SHUTDOWN = unchecked((int)0xC00D3E85);

        internal static void EnsureStartup(bool force = false)
        {
            lock (StartupGate)
            {
                if (_ready && !force) return;
                Check(MFStartup(MF_VERSION, 0), "MFStartup");
                _ready = true;
            }
        }

        public static long Pack2(int a, int b) { return ((long)a << 32) | (uint)b; }

        public static void Check(int hr, string what)
        {
            if (hr < 0) throw new COMException(what + " 失败 (0x" + hr.ToString("X8") + ")", hr);
        }

        internal static void SafeRelease(object com)
        {
            if (com != null)
            {
                try { Marshal.ReleaseComObject(com); } catch { }
            }
        }
    }

    /* 槽位顺序严格按 SDK 声明顺序排列，所有方法均标注 [PreserveSig] 防止 CLR 按 [out,retval] 错配栈帧。 */

    [ComImport, Guid("44AE0FA8-EA31-4109-8D2E-4CAE4997C555"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFMediaType
    {
        void _a00(); void _a01(); void _a02(); void _a03(); void _a04();
        void _a05(); void _a06(); void _a07(); void _a08(); void _a09();
        void _a10(); void _a11(); void _a12(); void _a13(); void _a14();
        void _a15(); void _a16(); void _a17();
        [PreserveSig] int SetUINT32([In] ref Guid key, int value);                    /* 18 */
        [PreserveSig] int SetUINT64([In] ref Guid key, long value);                   /* 19 */
        void _a20();
        [PreserveSig] int SetGUID([In] ref Guid key, [In] ref Guid value);            /* 21 */
        void _a22(); void _a23(); void _a24(); void _a25(); void _a26();
        void _a27(); void _a28(); void _a29();
        [PreserveSig] int GetMajorType(out Guid major);                               /* 30 */
        void _t31(); void _t32(); void _t33(); void _t34();
    }

    [ComImport, Guid("045FA593-8799-42B8-BC8D-8968C6453507"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFMediaBuffer
    {
        [PreserveSig] int Lock(out IntPtr buffer, out int maxLength, out int currentLength);
        [PreserveSig] int Unlock();
        [PreserveSig] int GetCurrentLength(out int length);
        [PreserveSig] int SetCurrentLength(int length);
        [PreserveSig] int GetMaxLength(out int length);
    }

    [ComImport, Guid("C40A00F2-B93A-4D80-AE8C-5A1C634F58E4"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFSample
    {
        void _a00(); void _a01(); void _a02(); void _a03(); void _a04();
        void _a05(); void _a06(); void _a07(); void _a08(); void _a09();
        void _a10(); void _a11(); void _a12(); void _a13(); void _a14();
        void _a15(); void _a16(); void _a17(); void _a18(); void _a19();
        void _a20(); void _a21(); void _a22(); void _a23(); void _a24();
        void _a25(); void _a26(); void _a27(); void _a28(); void _a29();
        [PreserveSig] int GetSampleFlags(out int flags);                 /* 30 */
        [PreserveSig] int SetSampleFlags(int flags);                     /* 31 */
        [PreserveSig] int GetSampleTime(out long time);                  /* 32 */
        [PreserveSig] int SetSampleTime(long time);                      /* 33 */
        [PreserveSig] int GetSampleDuration(out long dur);               /* 34 */
        [PreserveSig] int SetSampleDuration(long dur);                   /* 35 */
        void _s36();
        void _s37();
        [PreserveSig] int ConvertToContiguousBuffer(out IMFMediaBuffer buf);  /* 38 */
        [PreserveSig] int AddBuffer(IMFMediaBuffer buf);                 /* 39 */
        void _s40(); void _s41(); void _s42(); void _s43();
    }

    [ComImport, Guid("3137F1CD-FE5E-4805-A5D8-FB477448CB3D"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IMFSinkWriter
    {
        [PreserveSig] int AddStream(IMFMediaType targetType, out int streamIndex);
        [PreserveSig] int SetInputMediaType(int streamIndex, IMFMediaType inputType, IntPtr encodingParams);
        [PreserveSig] int BeginWriting();
        [PreserveSig] int WriteSample(int streamIndex, IMFSample sample);
        void _4(); void _5(); void _6(); void _7();
        [PreserveSig] int Finalize_();          /* 8: DoFinalize */
        void _9(); void _10();
    }

    /// <summary>把 BGRA 帧序列写成 H.264 MP4。</summary>
    internal sealed class Mp4Writer : IDisposable
    {
        private IMFSinkWriter _writer;
        private readonly int _stream;
        private readonly int _w, _h;
        private readonly long _durationPerFrame;
        private long _time;
        private bool _started;
        private bool _finalized;
        private bool _disposed;

        public Mp4Writer(string path, int width, int height, int fps, int bitrate)
        {
            _w = width; _h = height;
            _durationPerFrame = 10000000L / Math.Max(1, fps);   // 100ns 单位
            try { File.Delete(path); } catch { }

            IMFMediaType outType = null;
            IMFMediaType inType = null;
            try
            {
                int hr = 0;
                for (int attempt = 0; attempt < 5; attempt++)
                {
                    Mf.EnsureStartup(true);
                    hr = Mf.MFCreateSinkWriterFromURL(path, IntPtr.Zero, IntPtr.Zero, out _writer);
                    if (hr >= 0) break;
                    _writer = null;
                    if (hr != Mf.MF_E_SHUTDOWN) break;
                    Thread.Sleep(80);
                }
                Mf.Check(hr, "MFCreateSinkWriterFromURL");

                // 输出类型：H.264
                Mf.Check(Mf.MFCreateMediaType(out outType), "MFCreateMediaType(out)");
                Guid major = Mf.MFMediaType_Video, sub = Mf.MFVideoFormat_H264;
                int interlace = 2; // MFVideoInterlace_Progressive
                long par = Mf.Pack2(1, 1), size = Mf.Pack2(width, height), rate = Mf.Pack2(fps, 1);
                Mf.Check(outType.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref major), "major");
                Mf.Check(outType.SetGUID(ref Mf.MF_MT_SUBTYPE, ref sub), "subtype");
                Mf.Check(outType.SetUINT32(ref Mf.MF_MT_AVG_BITRATE, bitrate), "bitrate");
                Mf.Check(outType.SetUINT32(ref Mf.MF_MT_INTERLACE_MODE, interlace), "interlace");
                Mf.Check(outType.SetUINT64(ref Mf.MF_MT_FRAME_SIZE, size), "size");
                Mf.Check(outType.SetUINT64(ref Mf.MF_MT_FRAME_RATE, rate), "rate");
                Mf.Check(outType.SetUINT64(ref Mf.MF_MT_PIXEL_ASPECT_RATIO, par), "par");
                Mf.Check(_writer.AddStream(outType, out _stream), "AddStream");
                Mf.SafeRelease(outType); outType = null;

                // 输入类型：RGB32（SinkWriter 自带转换到 NV12）
                Mf.Check(Mf.MFCreateMediaType(out inType), "MFCreateMediaType(in)");
                Guid rgb = Mf.MFVideoFormat_RGB32;
                int independent = 1;
                Mf.Check(inType.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref major), "in major");
                Mf.Check(inType.SetGUID(ref Mf.MF_MT_SUBTYPE, ref rgb), "in subtype");
                Mf.Check(inType.SetUINT32(ref Mf.MF_MT_INTERLACE_MODE, interlace), "in interlace");
                Mf.Check(inType.SetUINT64(ref Mf.MF_MT_FRAME_SIZE, size), "in size");
                Mf.Check(inType.SetUINT64(ref Mf.MF_MT_FRAME_RATE, rate), "in rate");
                Mf.Check(inType.SetUINT64(ref Mf.MF_MT_PIXEL_ASPECT_RATIO, par), "in par");
                Mf.Check(inType.SetUINT32(ref Mf.MF_MT_ALL_SAMPLES_INDEPENDENT, independent), "in indep");
                Mf.Check(_writer.SetInputMediaType(_stream, inType, IntPtr.Zero), "SetInputMediaType");
                Mf.SafeRelease(inType); inType = null;

                Mf.Check(_writer.BeginWriting(), "BeginWriting");
                _started = true;
            }
            catch
            {
                Mf.SafeRelease(outType);
                Mf.SafeRelease(inType);
                Dispose();
                throw;
            }
        }

        /// <summary>写入一帧：pixels 为自上而下的 BGRA。</summary>
        public void WriteFrame(IntPtr pixels, int stride)
        {
            int rowBytes = _w * 4;
            IMFMediaBuffer buf = null;
            IMFSample sample = null;
            try
            {
                Mf.Check(Mf.MFCreateMemoryBuffer(rowBytes * _h, out buf), "MFCreateMemoryBuffer");
                IntPtr dst;
                int max, cur;
                Mf.Check(buf.Lock(out dst, out max, out cur), "Lock");
                try
                {
                    // MF 的 RGB32 默认自下而上
                    UIntPtr copyLen = (UIntPtr)(uint)rowBytes;
                    for (int y = 0; y < _h; y++)
                    {
                        IntPtr src = (IntPtr)((long)pixels + (long)(_h - 1 - y) * stride);
                        CopyMemory((IntPtr)((long)dst + (long)y * rowBytes), src, copyLen);
                    }
                }
                finally { buf.Unlock(); }
                Mf.Check(buf.SetCurrentLength(rowBytes * _h), "SetCurrentLength");

                Mf.Check(Mf.MFCreateSample(out sample), "MFCreateSample");
                Mf.Check(sample.AddBuffer(buf), "AddBuffer");
                Mf.Check(sample.SetSampleTime(_time), "SetSampleTime");
                Mf.Check(sample.SetSampleDuration(_durationPerFrame), "SetSampleDuration");
                Mf.Check(_writer.WriteSample(_stream, sample), "WriteSample");
                _time += _durationPerFrame;
            }
            finally
            {
                Mf.SafeRelease(sample);
                Mf.SafeRelease(buf);
            }
        }

        /// <summary>显式封口并检查 Finalize 错误（避免 Dispose 吞掉写盘失败）。</summary>
        public void Finish()
        {
            if (_disposed || !_started || _finalized) return;
            _finalized = true;
            Mf.Check(_writer.Finalize_(), "Finalize");
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try
            {
                if (_started && !_finalized && _writer != null)
                {
                    _finalized = true;
                    _writer.Finalize_();
                }
            }
            catch { }
            Mf.SafeRelease(_writer);
            _writer = null;
            _started = false;
        }

        [DllImport("kernel32.dll", EntryPoint = "RtlMoveMemory")]
        private static extern void CopyMemory(IntPtr dst, IntPtr src, UIntPtr cb);
    }
}
