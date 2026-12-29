using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;

namespace EnhancedSearchAddIn
{
    public static class RustCoreBridge
    {
        [ThreadStatic]
        private static JavaScriptSerializer _tlsJson;

        private static JavaScriptSerializer Json
        {
            get { return _tlsJson ?? (_tlsJson = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 }); }
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Ansi)]
        private static extern int lstrlenA(IntPtr ptr);

        [DllImport("enhanced_search_core.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern IntPtr es_invoke(byte[] reqUtf8);

        [DllImport("enhanced_search_core.dll", CallingConvention = CallingConvention.Cdecl)]
        private static extern void es_free(IntPtr ptr);

        private static string PtrToUtf8String(IntPtr ptr)
        {
            if (ptr == IntPtr.Zero) return string.Empty;
            int len = lstrlenA(ptr);
            if (len <= 0) return string.Empty;
            byte[] buf = new byte[len];
            Marshal.Copy(ptr, buf, 0, len);
            return Encoding.UTF8.GetString(buf);
        }

        public static object Invoke(string method, object paramsObj)
        {
            NativeBootstrap.EnsureInitialized();

            var envelope = new Dictionary<string, object>
            {
                { "method", method },
                { "params", paramsObj ?? new Dictionary<string, object>() }
            };
            string reqJson = Json.Serialize(envelope);
            byte[] utf8 = Encoding.UTF8.GetBytes(reqJson + "\0");

            IntPtr respPtr = es_invoke(utf8);
            string respJson;
            try
            {
                respJson = PtrToUtf8String(respPtr);
            }
            finally
            {
                if (respPtr != IntPtr.Zero) es_free(respPtr);
            }

            var resp = Json.Deserialize<Dictionary<string, object>>(respJson);
            if (resp == null || !resp.ContainsKey("ok") || !Convert.ToBoolean(resp["ok"]))
            {
                string err = (resp != null && resp.ContainsKey("error") && resp["error"] != null)
                    ? Convert.ToString(resp["error"])
                    : "Rust core call failed";
                DiagLog.Warn("RustCore", method + " failed: " + err);
                throw new InvalidOperationException(err);
            }
            return resp.ContainsKey("result") ? resp["result"] : null;
        }
    }
}
