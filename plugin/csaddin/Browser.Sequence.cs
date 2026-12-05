using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;

namespace LiquidGlassAddin
{
    /* 动画录制用的批量通道：背景只设一次，之后逐帧只喂卡片参数、直接取 JPEG。
       和 ShotMany 的区别是"一次背景 N 帧"，省掉每帧重发整张背景的开销。 */
    internal static partial class Browser
    {
        internal static List<byte[]> ShotSequence(string bgPath, int w, int h,
                                                  List<Dictionary<string, object>> cards, double quality)
        {
            var list = new List<byte[]>(cards.Count);
            if (cards == null || cards.Count == 0) return list;

            lock (Gate)
            {
                Exception last = null;
                for (int attempt = 0; attempt < 2; attempt++)
                {
                    try
                    {
                        Ensure();
                        EnsurePage();
                        if (w != _w || h != _h)
                        {
                            Send("Emulation.setDeviceMetricsOverride",
                                 P("width", w, "height", h, "deviceScaleFactor", 1, "mobile", false));
                            _w = w; _h = h;
                        }

                        string bg = Renderer.DataUrl(bgPath);
                        Send("Runtime.evaluate", P("expression",
                            "window.__lgSeq(" + Json.Write(bg) + "," + w + "," + h + ")", "returnByValue", true));

                        string st = "";
                        var deadline = DateTime.UtcNow.AddSeconds(20);
                        while (DateTime.UtcNow < deadline)
                        {
                            var r = Send("Runtime.evaluate", P("expression",
                                "window.__LG_SEQ_READY__?'ok':(window.__LG_SEQ_ERR__||'')", "returnByValue", true));
                            st = Convert.ToString(Value(r));
                            if (!string.IsNullOrEmpty(st)) break;
                            Thread.Sleep(4);
                        }
                        if (st != "ok") throw new Exception("序列初始化失败：" + Renderer.Tail(st, 200));

                        Send("Runtime.evaluate", P("expression",
                            "window.__LG_Q__=" + quality.ToString("0.###", CultureInfo.InvariantCulture), "returnByValue", true));

                        foreach (var card in cards)
                        {
                            var r = Send("Runtime.evaluate", P("expression",
                                "window.__lgFrame(" + Json.Write(card) + ")", "returnByValue", true));
                            string url = Convert.ToString(Value(r));
                            int k = url.IndexOf("base64,", StringComparison.Ordinal);
                            if (k < 0) throw new Exception("帧数据异常：" + Renderer.Tail(url, 120));
                            list.Add(Convert.FromBase64String(url.Substring(k + 7)));
                        }
                        return list;
                    }
                    catch (Exception ex)
                    {
                        last = ex;
                        list.Clear();
                        Connect.Log("ShotSequence #" + attempt + " " + ex.Message);
                        Reset();
                    }
                }
                throw last ?? new Exception("逐帧渲染失败");
            }
        }
    }
}
