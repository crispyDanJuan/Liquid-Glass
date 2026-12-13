using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using LiquidGlass.Media;

namespace LiquidGlassPromo
{
    internal sealed class FlacAudioData
    {
        public byte[] PcmBytes;
        public int SampleRate;
        public int Channels;
        public int BitsPerSample;
        public double DurationSec;
        public float[] Energy; // normalized 0..1 per video frame
        public float[] Punch;  // transient onset spike 0..1 per video frame
    }

    internal static class AudioMf
    {
        public const int MF_SOURCE_READER_FIRST_AUDIO_STREAM = unchecked((int)0xFFFFFFFD);
        public const int MF_SOURCE_READERF_ENDOFSTREAM = 0x00000002;

        [DllImport("mfreadwrite.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        public static extern int MFCreateSourceReaderFromURL(string pwszURL, IntPtr pAttributes, out IAudioSourceReader ppSourceReader);

        public static Guid MFMediaType_Audio = new Guid("73647561-0000-0010-8000-00AA00389B71");
        public static Guid MFAudioFormat_PCM = new Guid("00000001-0000-0010-8000-00AA00389B71");
        public static Guid MFAudioFormat_AAC = new Guid("00001610-0000-0010-8000-00AA00389B71");

        public static Guid MF_MT_AUDIO_NUM_CHANNELS = new Guid("37e48bf5-645e-4c5b-89de-ada9e29b696a");
        public static Guid MF_MT_AUDIO_SAMPLES_PER_SECOND = new Guid("5faeeae7-0290-4c31-9e8a-c534f68d9dba");
        public static Guid MF_MT_AUDIO_AVG_BYTES_PER_SECOND = new Guid("1aab75c8-cfef-451c-ab95-ac034b8e1731");
        public static Guid MF_MT_AUDIO_BLOCK_ALIGNMENT = new Guid("322de230-9eeb-43bd-ab7a-ff412251541d");
        public static Guid MF_MT_AUDIO_BITS_PER_SAMPLE = new Guid("f2deb57f-40fa-4764-aa33-ed4f2d1ff669");
        public static Guid MF_MT_AAC_PAYLOAD_TYPE = new Guid("bfbabe79-7434-4d1c-94f0-72a3b9e17188");
        public static Guid MF_MT_AAC_AUDIO_PROFILE_LEVEL_INDICATION = new Guid("7632f0e6-9538-4d61-acda-ea29c8c14456");

        [ComImport, Guid("44AE0FA8-EA31-4109-8D2E-4CAE4997C555"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        public interface IAudioMediaType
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
        public interface IAudioSourceReader
        {
            [PreserveSig] int GetStreamSelection(int dwStreamIndex, out bool pfSelected);
            [PreserveSig] int SetStreamSelection(int dwStreamIndex, bool fSelected);
            [PreserveSig] int GetNativeMediaType(int dwStreamIndex, int dwMediaTypeIndex, out IAudioMediaType ppMediaType);
            [PreserveSig] int GetCurrentMediaType(int dwStreamIndex, out IAudioMediaType ppMediaType);
            [PreserveSig] int SetCurrentMediaType(int dwStreamIndex, IntPtr pdwReserved, IMFMediaType ppMediaType);
            [PreserveSig] int SetCurrentPosition([In] ref Guid guidTimeFormat, IntPtr varPosition);
            [PreserveSig] int ReadSample(int dwStreamIndex, int dwControlFlags, out int pdwActualStreamIndex, out int pdwStreamFlags, out long pllTimestamp, out IMFSample ppSample);
            [PreserveSig] int Flush(int dwStreamIndex);
            [PreserveSig] int GetServiceForStream(int dwStreamIndex, [In] ref Guid guidService, [In] ref Guid riid, out IntPtr ppvObject);
            [PreserveSig] int GetPresentationAttribute(int dwStreamIndex, [In] ref Guid guidAttribute, IntPtr pvarAttribute);
        }

        public static FlacAudioData DecodeAudio(string path, int videoFps,
            double startSec = 0.0, double maxDurSec = 0.0, double fadeInSec = 0.0, double fadeOutSec = 0.0)
        {
            Mf.EnsureStartup(true);
            IAudioSourceReader reader = null;
            IMFMediaType reqType = null;
            IAudioMediaType curType = null;
            try
            {
                Mf.Check(MFCreateSourceReaderFromURL(path, IntPtr.Zero, out reader), "MFCreateSourceReaderFromURL(audio)");

                Mf.Check(Mf.MFCreateMediaType(out reqType), "MFCreateMediaType(pcm)");
                Guid major = MFMediaType_Audio, pcm = MFAudioFormat_PCM;
                Mf.Check(reqType.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref major), "audio major");
                Mf.Check(reqType.SetGUID(ref Mf.MF_MT_SUBTYPE, ref pcm), "audio subtype pcm");
                Mf.Check(reqType.SetUINT32(ref MF_MT_AUDIO_BITS_PER_SAMPLE, 16), "audio bits=16");
                Mf.Check(reqType.SetUINT32(ref MF_MT_AUDIO_NUM_CHANNELS, 2), "audio ch=2");
                Mf.Check(reader.SetCurrentMediaType(MF_SOURCE_READER_FIRST_AUDIO_STREAM, IntPtr.Zero, reqType), "SetCurrentMediaType(audio)");
                Mf.SafeRelease(reqType); reqType = null;

                Mf.Check(reader.GetCurrentMediaType(MF_SOURCE_READER_FIRST_AUDIO_STREAM, out curType), "GetCurrentMediaType(audio)");
                int sr = 44100, ch = 2, bits = 16;
                curType.GetUINT32(ref MF_MT_AUDIO_SAMPLES_PER_SECOND, out sr);
                curType.GetUINT32(ref MF_MT_AUDIO_NUM_CHANNELS, out ch);
                curType.GetUINT32(ref MF_MT_AUDIO_BITS_PER_SAMPLE, out bits);
                Mf.SafeRelease(curType); curType = null;

                var ms = new MemoryStream(16 * 1024 * 1024);
                while (true)
                {
                    int actualIdx, flags;
                    long ts;
                    IMFSample sample;
                    Mf.Check(reader.ReadSample(MF_SOURCE_READER_FIRST_AUDIO_STREAM, 0, out actualIdx, out flags, out ts, out sample), "ReadSample(audio)");
                    if (sample != null)
                    {
                        IMFMediaBuffer buf = null;
                        try
                        {
                            Mf.Check(sample.ConvertToContiguousBuffer(out buf), "ConvertToContiguousBuffer(audio)");
                            IntPtr ptr;
                            int maxLen, curLen;
                            Mf.Check(buf.Lock(out ptr, out maxLen, out curLen), "Lock(audio)");
                            try
                            {
                                if (curLen > 0)
                                {
                                    var tmp = new byte[curLen];
                                    Marshal.Copy(ptr, tmp, 0, curLen);
                                    ms.Write(tmp, 0, curLen);
                                }
                            }
                            finally { buf.Unlock(); }
                        }
                        finally
                        {
                            Mf.SafeRelease(buf);
                            Mf.SafeRelease(sample);
                        }
                    }
                    if ((flags & MF_SOURCE_READERF_ENDOFSTREAM) != 0) break;
                }

                byte[] pcmBytes = ms.ToArray();
                int bytesPerSampleFrame = Math.Max(1, ch * (bits / 8));
                if (startSec > 0.0 || maxDurSec > 0.0)
                {
                    int startByte = Math.Max(0, (int)Math.Round(startSec * sr) * bytesPerSampleFrame);
                    startByte = Math.Min(pcmBytes.Length, startByte - (startByte % bytesPerSampleFrame));
                    int maxBytes = maxDurSec > 0.0 ? (int)Math.Round(maxDurSec * sr) * bytesPerSampleFrame : (pcmBytes.Length - startByte);
                    maxBytes = Math.Max(0, Math.Min(pcmBytes.Length - startByte, maxBytes - (maxBytes % bytesPerSampleFrame)));
                    var sliced = new byte[maxBytes];
                    if (maxBytes > 0) Buffer.BlockCopy(pcmBytes, startByte, sliced, 0, maxBytes);
                    pcmBytes = sliced;
                }
                int totalSampleFrames = pcmBytes.Length / bytesPerSampleFrame;
                if (fadeInSec > 0.0 && totalSampleFrames > 0)
                {
                    int fadeInSamples = Math.Min(totalSampleFrames, (int)Math.Round(fadeInSec * sr));
                    for (int s = 0; s < fadeInSamples; s++)
                    {
                        double g = (double)s / Math.Max(1, fadeInSamples);
                        g = g * g * (3.0 - 2.0 * g);
                        int off = s * bytesPerSampleFrame;
                        for (int c = 0; c < ch; c++)
                        {
                            int o = off + c * 2;
                            if (o + 1 >= pcmBytes.Length) break;
                            short v = (short)(pcmBytes[o] | (pcmBytes[o + 1] << 8));
                            short nv = (short)Math.Round(v * g);
                            pcmBytes[o] = (byte)(nv & 0xFF);
                            pcmBytes[o + 1] = (byte)((nv >> 8) & 0xFF);
                        }
                    }
                }
                if (fadeOutSec > 0.0 && totalSampleFrames > 0)
                {
                    int fadeOutSamples = Math.Min(totalSampleFrames, (int)Math.Round(fadeOutSec * sr));
                    int startFade = totalSampleFrames - fadeOutSamples;
                    for (int s = startFade; s < totalSampleFrames; s++)
                    {
                        double g = 1.0 - (double)(s - startFade) / Math.Max(1, fadeOutSamples);
                        g = g * g * (3.0 - 2.0 * g);
                        int off = s * bytesPerSampleFrame;
                        for (int c = 0; c < ch; c++)
                        {
                            int o = off + c * 2;
                            if (o + 1 >= pcmBytes.Length) break;
                            short v = (short)(pcmBytes[o] | (pcmBytes[o + 1] << 8));
                            short nv = (short)Math.Round(v * g);
                            pcmBytes[o] = (byte)(nv & 0xFF);
                            pcmBytes[o + 1] = (byte)((nv >> 8) & 0xFF);
                        }
                    }
                }
                double durSec = (double)pcmBytes.Length / ((double)sr * bytesPerSampleFrame);

                int nFrames = Math.Max(1, (int)Math.Ceiling(durSec * videoFps));
                float[] energy = new float[nFrames];
                float[] punch = new float[nFrames];
                double samplesPerVidFrame = (double)sr / videoFps;

                float maxRms = 1e-4f;
                for (int f = 0; f < nFrames; f++)
                {
                    int s0 = (int)(f * samplesPerVidFrame);
                    int s1 = Math.Min(pcmBytes.Length / bytesPerSampleFrame, (int)((f + 1) * samplesPerVidFrame));
                    double sumSq = 0;
                    int cnt = 0;
                    for (int s = s0; s < s1; s++)
                    {
                        int off = s * bytesPerSampleFrame;
                        if (off + 3 >= pcmBytes.Length) break;
                        short l = (short)(pcmBytes[off] | (pcmBytes[off + 1] << 8));
                        short r = (short)(pcmBytes[off + 2] | (pcmBytes[off + 3] << 8));
                        double mono = (l + r) * (0.5 / 32768.0);
                        sumSq += mono * mono;
                        cnt++;
                    }
                    float rms = cnt > 0 ? (float)Math.Sqrt(sumSq / cnt) : 0f;
                    energy[f] = rms;
                    if (rms > maxRms) maxRms = rms;
                }

                for (int f = 0; f < nFrames; f++)
                {
                    energy[f] = Math.Min(1f, energy[f] / maxRms);
                    float prev = f > 0 ? energy[f - 1] : 0f;
                    float diff = Math.Max(0f, energy[f] - prev);
                    punch[f] = Math.Min(1f, diff * 4.5f);
                }
                // 平滑 punch 衰减，让视觉冲击有弹性余韵
                for (int f = 1; f < nFrames; f++)
                    punch[f] = Math.Max(punch[f], punch[f - 1] * 0.80f);

                return new FlacAudioData
                {
                    PcmBytes = pcmBytes,
                    SampleRate = sr,
                    Channels = ch,
                    BitsPerSample = bits,
                    DurationSec = durSec,
                    Energy = energy,
                    Punch = punch
                };
            }
            finally
            {
                Mf.SafeRelease(curType);
                Mf.SafeRelease(reqType);
                Mf.SafeRelease(reader);
            }
        }
    }

    internal sealed class AvMp4Writer : IDisposable
    {
        private IMFSinkWriter _writer;
        private readonly int _vStream;
        private readonly int _aStream;
        private readonly int _w, _h;
        private readonly long _vDur;
        private long _vTime;
        private long _aTime;
        private readonly int _sr, _ch, _blockAlign;
        private bool _started;
        private bool _finalized;
        private bool _disposed;

        [DllImport("kernel32.dll", EntryPoint = "RtlMoveMemory", ExactSpelling = true)]
        private static extern void CopyMemory(IntPtr dst, IntPtr src, UIntPtr length);

        public AvMp4Writer(string path, int width, int height, int fps, int vBitrate, int sampleRate, int channels, int aBitrateBytesPerSec)
        {
            _w = width; _h = height;
            _vDur = 10000000L / Math.Max(1, fps);
            _sr = sampleRate; _ch = channels; _blockAlign = channels * 2;
            try { File.Delete(path); } catch { }

            IMFMediaType vOut = null, vIn = null, aOut = null, aIn = null;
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
                Mf.Check(hr, "MFCreateSinkWriterFromURL(AV)");

                // Stream 0: H.264 Video
                Guid vMajor = Mf.MFMediaType_Video, vSub = Mf.MFVideoFormat_H264, rgb = Mf.MFVideoFormat_RGB32;
                long par = Mf.Pack2(1, 1), size = Mf.Pack2(width, height), rate = Mf.Pack2(fps, 1);
                Mf.Check(Mf.MFCreateMediaType(out vOut), "vOut");
                Mf.Check(vOut.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref vMajor), "vOut major");
                Mf.Check(vOut.SetGUID(ref Mf.MF_MT_SUBTYPE, ref vSub), "vOut sub");
                Mf.Check(vOut.SetUINT32(ref Mf.MF_MT_AVG_BITRATE, vBitrate), "vOut br");
                Mf.Check(vOut.SetUINT32(ref Mf.MF_MT_INTERLACE_MODE, 2), "vOut interlace");
                Mf.Check(vOut.SetUINT64(ref Mf.MF_MT_FRAME_SIZE, size), "vOut size");
                Mf.Check(vOut.SetUINT64(ref Mf.MF_MT_FRAME_RATE, rate), "vOut rate");
                Mf.Check(vOut.SetUINT64(ref Mf.MF_MT_PIXEL_ASPECT_RATIO, par), "vOut par");
                Mf.Check(_writer.AddStream(vOut, out _vStream), "AddStream(video)");
                Mf.SafeRelease(vOut); vOut = null;

                Mf.Check(Mf.MFCreateMediaType(out vIn), "vIn");
                Mf.Check(vIn.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref vMajor), "vIn major");
                Mf.Check(vIn.SetGUID(ref Mf.MF_MT_SUBTYPE, ref rgb), "vIn sub");
                Mf.Check(vIn.SetUINT32(ref Mf.MF_MT_INTERLACE_MODE, 2), "vIn interlace");
                Mf.Check(vIn.SetUINT64(ref Mf.MF_MT_FRAME_SIZE, size), "vIn size");
                Mf.Check(vIn.SetUINT64(ref Mf.MF_MT_FRAME_RATE, rate), "vIn rate");
                Mf.Check(vIn.SetUINT64(ref Mf.MF_MT_PIXEL_ASPECT_RATIO, par), "vIn par");
                Mf.Check(vIn.SetUINT32(ref Mf.MF_MT_ALL_SAMPLES_INDEPENDENT, 1), "vIn indep");
                Mf.Check(_writer.SetInputMediaType(_vStream, vIn, IntPtr.Zero), "SetInputMediaType(video)");
                Mf.SafeRelease(vIn); vIn = null;

                // Stream 1: AAC Audio
                Guid aMajor = AudioMf.MFMediaType_Audio, aac = AudioMf.MFAudioFormat_AAC, pcm = AudioMf.MFAudioFormat_PCM;
                Mf.Check(Mf.MFCreateMediaType(out aOut), "aOut");
                Mf.Check(aOut.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref aMajor), "aOut major");
                Mf.Check(aOut.SetGUID(ref Mf.MF_MT_SUBTYPE, ref aac), "aOut sub");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AUDIO_BITS_PER_SAMPLE, 16), "aOut bits");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AUDIO_SAMPLES_PER_SECOND, sampleRate), "aOut sr");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AUDIO_NUM_CHANNELS, channels), "aOut ch");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AUDIO_AVG_BYTES_PER_SECOND, aBitrateBytesPerSec), "aOut br");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AAC_PAYLOAD_TYPE, 0), "aOut payload");
                Mf.Check(aOut.SetUINT32(ref AudioMf.MF_MT_AAC_AUDIO_PROFILE_LEVEL_INDICATION, 0x29), "aOut profile");
                Mf.Check(_writer.AddStream(aOut, out _aStream), "AddStream(audio)");
                Mf.SafeRelease(aOut); aOut = null;

                Mf.Check(Mf.MFCreateMediaType(out aIn), "aIn");
                Mf.Check(aIn.SetGUID(ref Mf.MF_MT_MAJOR_TYPE, ref aMajor), "aIn major");
                Mf.Check(aIn.SetGUID(ref Mf.MF_MT_SUBTYPE, ref pcm), "aIn sub");
                Mf.Check(aIn.SetUINT32(ref AudioMf.MF_MT_AUDIO_BITS_PER_SAMPLE, 16), "aIn bits");
                Mf.Check(aIn.SetUINT32(ref AudioMf.MF_MT_AUDIO_SAMPLES_PER_SECOND, sampleRate), "aIn sr");
                Mf.Check(aIn.SetUINT32(ref AudioMf.MF_MT_AUDIO_NUM_CHANNELS, channels), "aIn ch");
                Mf.Check(aIn.SetUINT32(ref AudioMf.MF_MT_AUDIO_BLOCK_ALIGNMENT, _blockAlign), "aIn align");
                Mf.Check(aIn.SetUINT32(ref AudioMf.MF_MT_AUDIO_AVG_BYTES_PER_SECOND, sampleRate * _blockAlign), "aIn bps");
                Mf.Check(_writer.SetInputMediaType(_aStream, aIn, IntPtr.Zero), "SetInputMediaType(audio)");
                Mf.SafeRelease(aIn); aIn = null;

                Mf.Check(_writer.BeginWriting(), "BeginWriting(AV)");
                _started = true;
            }
            catch
            {
                Mf.SafeRelease(vOut); Mf.SafeRelease(vIn);
                Mf.SafeRelease(aOut); Mf.SafeRelease(aIn);
                Dispose();
                throw;
            }
        }

        public long VideoTime100ns => _vTime;
        public long AudioTime100ns => _aTime;

        public void WriteVideoFrame(IntPtr pixels, int stride)
        {
            int rowBytes = _w * 4;
            IMFMediaBuffer buf = null;
            IMFSample sample = null;
            try
            {
                Mf.Check(Mf.MFCreateMemoryBuffer(rowBytes * _h, out buf), "MFCreateMemoryBuffer(v)");
                IntPtr dst; int max, cur;
                Mf.Check(buf.Lock(out dst, out max, out cur), "Lock(v)");
                try
                {
                    UIntPtr copyLen = (UIntPtr)(uint)rowBytes;
                    for (int y = 0; y < _h; y++)
                    {
                        IntPtr src = (IntPtr)((long)pixels + (long)(_h - 1 - y) * stride);
                        CopyMemory((IntPtr)((long)dst + (long)y * rowBytes), src, copyLen);
                    }
                }
                finally { buf.Unlock(); }
                Mf.Check(buf.SetCurrentLength(rowBytes * _h), "SetCurrentLength(v)");

                Mf.Check(Mf.MFCreateSample(out sample), "MFCreateSample(v)");
                Mf.Check(sample.AddBuffer(buf), "AddBuffer(v)");
                Mf.Check(sample.SetSampleTime(_vTime), "SetSampleTime(v)");
                Mf.Check(sample.SetSampleDuration(_vDur), "SetSampleDuration(v)");
                Mf.Check(_writer.WriteSample(_vStream, sample), "WriteSample(v)");
                _vTime += _vDur;
            }
            finally
            {
                Mf.SafeRelease(sample);
                Mf.SafeRelease(buf);
            }
        }

        public void WriteAudioChunk(byte[] pcmBytes, int offset, int count)
        {
            if (count <= 0) return;
            int samples = count / _blockAlign;
            if (samples <= 0) return;
            long dur = (long)Math.Round(samples * 10000000.0 / _sr);

            IMFMediaBuffer buf = null;
            IMFSample sample = null;
            try
            {
                Mf.Check(Mf.MFCreateMemoryBuffer(count, out buf), "MFCreateMemoryBuffer(a)");
                IntPtr dst; int max, cur;
                Mf.Check(buf.Lock(out dst, out max, out cur), "Lock(a)");
                try { Marshal.Copy(pcmBytes, offset, dst, count); }
                finally { buf.Unlock(); }
                Mf.Check(buf.SetCurrentLength(count), "SetCurrentLength(a)");

                Mf.Check(Mf.MFCreateSample(out sample), "MFCreateSample(a)");
                Mf.Check(sample.AddBuffer(buf), "AddBuffer(a)");
                Mf.Check(sample.SetSampleTime(_aTime), "SetSampleTime(a)");
                Mf.Check(sample.SetSampleDuration(dur), "SetSampleDuration(a)");
                Mf.Check(_writer.WriteSample(_aStream, sample), "WriteSample(a)");
                _aTime += dur;
            }
            finally
            {
                Mf.SafeRelease(sample);
                Mf.SafeRelease(buf);
            }
        }

        public void Finish()
        {
            if (_finalized) return;
            if (_writer != null && _started)
            {
                _finalized = true;
                Mf.Check(_writer.Finalize_(), "Finalize_(AV)");
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (_writer != null)
            {
                if (_started && !_finalized) { try { _writer.Finalize_(); } catch { } }
                Mf.SafeRelease(_writer);
                _writer = null;
            }
        }
    }
}
