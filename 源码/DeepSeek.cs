using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace Chage {
    internal sealed class AiSettings {
        internal const string DefaultPath = @"Software\Chage\ExcelToolbox\DeepSeek";
        readonly string path;

        internal AiSettings(string path = DefaultPath) { this.path = path; }

        internal string ReadKey() {
            using (var store = Registry.CurrentUser.OpenSubKey(path)) {
                var bytes = store == null ? null : store.GetValue("ApiKey") as byte[];
                if (bytes == null) return "";
                var clear = ProtectedData.Unprotect(bytes, null, DataProtectionScope.CurrentUser);
                try { return Encoding.UTF8.GetString(clear); }
                finally { Array.Clear(clear, 0, clear.Length); }
            }
        }

        internal void SaveKey(string input) {
            string key = input.Trim();
            using (var store = Registry.CurrentUser.CreateSubKey(path)) {
                if (key.Length == 0) {
                    store.DeleteValue("ApiKey", false);
                    return;
                }
                if (key.Any(c => c <= ' ' || c > '~'))
                    throw new InvalidOperationException("密钥中含有空格或非英文字符，请重新复制完整的官方 API 密钥。");
                var clear = Encoding.UTF8.GetBytes(key);
                try {
                    store.SetValue("ApiKey", ProtectedData.Protect(clear, null, DataProtectionScope.CurrentUser),
                        RegistryValueKind.Binary);
                } finally { Array.Clear(clear, 0, clear.Length); }
            }
        }

        internal string ReadModel() {
            using (var store = Registry.CurrentUser.OpenSubKey(path))
                return store != null && (string)store.GetValue("Model", "") == DeepSeek.Pro ? DeepSeek.Pro : DeepSeek.Flash;
        }

        internal void SaveModel(string model) {
            using (var store = Registry.CurrentUser.CreateSubKey(path)) store.SetValue("Model", model);
        }
    }

    internal sealed class AiMessage {
        public string role { get; private set; }
        public string content { get; private set; }
        internal AiMessage(string role, string content) { this.role = role; this.content = content; }
    }

    internal sealed class DeepSeek {
        internal const string Flash = "deepseek-flash";
        internal const string Pro = "deepseek-v4-pro";
        internal const string Endpoint = "https://api.deepseek.com/chat/completions";
        internal const string KeysPage = "https://platform.deepseek.com/api_keys";
        internal static readonly DeepSeek Official = new DeepSeek(new HttpClient(new HttpClientHandler {
            AllowAutoRedirect = false, SslProtocols = SslProtocols.Tls12
        }) { Timeout = Timeout.InfiniteTimeSpan });
        readonly HttpClient client;
        readonly TimeSpan timeout;

        internal DeepSeek(HttpClient client, TimeSpan? timeout = null) {
            this.client = client;
            this.timeout = timeout ?? TimeSpan.FromMinutes(3);
        }

        sealed class Delta { public string content { get; set; } }
        sealed class Choice { public Delta delta { get; set; } public string finish_reason { get; set; } }
        sealed class Chunk { public Choice[] choices { get; set; } public object error { get; set; } }

        static string ServiceError(int status) {
            switch (status) {
                case 401: return "DeepSeek 官方密钥无效或已过期，请在「设置」中更换密钥。";
                case 402: return "DeepSeek 账户余额不足，请到官方平台查看余额。";
                case 403: return "当前密钥缺少访问权限，请检查 DeepSeek 账户和密钥。";
                case 400: case 422: return "DeepSeek 未接受本次请求，请缩小选区、精简问题或开始新对话后重试。";
                case 429: return "DeepSeek 请求过于频繁，请稍后重试。";
                default: return "DeepSeek 请求失败（HTTP " + status + "），请稍后重试。";
            }
        }

        internal async Task<string> Answer(string key, string model, IList<AiMessage> messages,
            Action<string> onText, CancellationToken token) {
            if (model != Flash && model != Pro) throw new InvalidOperationException("请选择 Flash 或 V4 Pro。");
            if (String.IsNullOrEmpty(key) || key.Any(c => c <= ' ' || c > '~'))
                throw new InvalidOperationException("DeepSeek 官方密钥格式有误，请在「设置」中重新保存。");
            if (messages.Sum(m => (long)m.content.Length) > 600000)
                throw new InvalidOperationException("本次对话内容较长，请缩短问题、缩小选区或点击「新对话」。");

            var json = new JavaScriptSerializer { MaxJsonLength = 8 * 1024 * 1024 };
            using (var request = new HttpRequestMessage(HttpMethod.Post, Endpoint))
            using (var deadline = CancellationTokenSource.CreateLinkedTokenSource(token)) {
                deadline.CancelAfter(timeout);
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", key);
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("text/event-stream"));
                request.Content = new StringContent(json.Serialize(new { model = model, messages = messages, stream = true }),
                    Encoding.UTF8, "application/json");
                try {
                    using (var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, deadline.Token).ConfigureAwait(false)) {
                        if (!response.IsSuccessStatusCode) throw new InvalidOperationException(ServiceError((int)response.StatusCode));
                        using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        using (deadline.Token.Register(stream.Dispose))
                        using (var reader = new StreamReader(stream, Encoding.UTF8)) {
                            var answer = new StringBuilder();
                            string line;
                            while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null) {
                                deadline.Token.ThrowIfCancellationRequested();
                                if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                                string data = line.Substring(5).Trim();
                                if (data.Length == 0) continue;
                                if (data == "[DONE]") {
                                    if (answer.Length == 0) throw new InvalidOperationException("DeepSeek 返回了空回答，请重新提问。");
                                    return answer.ToString();
                                }
                                var chunk = json.Deserialize<Chunk>(data);
                                if (chunk == null || chunk.error != null) throw new InvalidOperationException("DeepSeek 生成回答时出错，请重试。");
                                if (chunk.choices == null || chunk.choices.Length == 0) continue;
                                var choice = chunk.choices[0];
                                if (choice.delta != null && !String.IsNullOrEmpty(choice.delta.content)) {
                                    answer.Append(choice.delta.content);
                                    onText(choice.delta.content);
                                }
                                if (choice.finish_reason != null && choice.finish_reason != "stop")
                                    throw new InvalidOperationException(choice.finish_reason == "length"
                                        ? "回答已达到模型输出上限，请缩小问题范围后重试。"
                                        : "DeepSeek 提前结束了本次回答，请调整问题后重试。");
                            }
                            throw new IOException();
                        }
                    }
                } catch (Exception ex) {
                    token.ThrowIfCancellationRequested();
                    if (deadline.IsCancellationRequested || ex is OperationCanceledException)
                        throw new InvalidOperationException("连接 DeepSeek 超时，请稍后重试。");
                    if (ex is InvalidOperationException) throw;
                    throw new InvalidOperationException("未收到完整的 DeepSeek 回答，请检查网络连接后重试。", ex);
                }
            }
        }
    }
}
