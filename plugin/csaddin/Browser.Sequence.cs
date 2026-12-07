using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;

namespace LiquidGlassAddin
{
    /* 动画录制用的浏览器批量通道（保留作兜底/兼容）：
       去掉多余 setDeviceMetricsOverride、使用 awaitPromise 替代 4ms 轮询、SendRaw 免 JSON 反序列化。 */
    internal static partial class Browser
    {
        internal static List<byte[]> ShotSequence(string bgPath, int w, int h,
                                                  List<Dictionary<string, object>> cards, double quality)
        {
            var list = new List<byte[]>(cards != null ? cards.Count : 0);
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

                        string bg = Renderer.DataUrl(bgPath);
                        var init = Send("Runtime.evaluate", P(
                            "expression", "window.__lgSeq(" + Json.Write(bg) + "," + w + "," + h + ")",
                            "awaitPromise", true,
                            "returnByValue", true));
                        CheckEval(init, "序列初始化失败");

                        Send("Runtime.evaluate", P(
                            "expression", "window.__LG_Q__=" + quality.ToString("0.###", CultureInfo.InvariantCulture),
                            "returnByValue", true));

                        foreach (var card in cards)
                        {
                            string raw = SendRaw("Runtime.evaluate", P(
                                "expression", "window.__lgFrame(" + Json.Write(card) + ")",
                                "returnByValue", true));
                            if (raw.IndexOf("\"exceptionDetails\"", StringComparison.Ordinal) >= 0)
                                throw new Exception("帧渲染异常：" + Renderer.Tail(raw, 200));
                            int k = raw.IndexOf("base64,", StringComparison.Ordinal);
                            if (k < 0) throw new Exception("帧数据异常：" + Renderer.Tail(raw, 120));
                            k += 7;
                            int end = raw.IndexOf('"', k);
                            if (end <= k) throw new Exception("帧数据截断");
                            list.Add(Convert.FromBase64String(raw.Substring(k, end - k)));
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
