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
    internal sealed class AiPlatform {
        internal const string Flash = "deepseek-flash";
        internal const string Pro = "deepseek-v4-pro";
        internal const string ModelsPage = "https://cloud.siliconflow.cn/models?types=chat";
        internal static readonly AiPlatform DeepSeek = new AiPlatform("DeepSeek", "DeepSeek 官方",
            "https://api.deepseek.com/chat/completions", "https://platform.deepseek.com/api_keys", Flash);
        internal static readonly AiPlatform SiliconFlow = new AiPlatform("SiliconFlow", "硅基流动",
            "https://api.siliconflow.cn/v1/chat/completions", "https://cloud.siliconflow.cn/account/ak", "deepseek-ai/DeepSeek-V4.1-Flash");
        internal readonly string Id, Name, Endpoint, KeysPage, DefaultModel;

        AiPlatform(string id, string name, string endpoint, string keysPage, string defaultModel) {
            Id = id; Name = name; Endpoint = endpoint; KeysPage = keysPage; DefaultModel = defaultModel;
        }

        public override string ToString() { return Name; }

        internal string ModelId(string input) {
            string id = (input ?? "").Trim();
            if (this == DeepSeek) {
                if (id != Flash && id != Pro) throw new InvalidOperationException("请选择 Flash 或 V4 Pro。");
            } else if (id.Length == 0 || id.Any(c => Char.IsWhiteSpace(c) || Char.IsControl(c)) ||
                id.Contains("://") || (id.StartsWith("sk-", StringComparison.OrdinalIgnoreCase) && !id.Contains("/"))) {
                throw new InvalidOperationException("请从硅基流动「模型广场」复制完整的对话模型 ID，粘贴到「模型 ID」中。");
            }
            return id;
        }
    }

    internal sealed class AiSettings {
        internal const string DefaultPath = @"Software\Chage\ExcelToolbox";
        readonly string path;

        internal AiSettings(string path = DefaultPath) { this.path = path; }

        string Profile(AiPlatform platform) { return path + "\\" + platform.Id; }

        internal AiPlatform ReadPlatform() {
            using (var store = Registry.CurrentUser.OpenSubKey(path))
                return store != null && Object.Equals(store.GetValue("AiProvider"), AiPlatform.SiliconFlow.Id)
                    ? AiPlatform.SiliconFlow : AiPlatform.DeepSeek;
        }

        internal void SavePlatform(AiPlatform platform) {
            using (var store = Registry.CurrentUser.CreateSubKey(path)) store.SetValue("AiProvider", platform.Id);
        }

        internal string ReadKey(AiPlatform platform) {
            using (var store = Registry.CurrentUser.OpenSubKey(Profile(platform))) {
                var bytes = store == null ? null : store.GetValue("ApiKey") as byte[];
                if (bytes == null) return "";
                var clear = ProtectedData.Unprotect(bytes, null, DataProtectionScope.CurrentUser);
                try { return Encoding.UTF8.GetString(clear); }
                finally { Array.Clear(clear, 0, clear.Length); }
            }
        }

        internal void SaveKey(AiPlatform platform, string input) {
            string key = input.Trim();
            using (var store = Registry.CurrentUser.CreateSubKey(Profile(platform))) {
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

        internal string ReadModel(AiPlatform platform) {
            using (var store = Registry.CurrentUser.OpenSubKey(Profile(platform))) {
                string saved = store == null ? null : store.GetValue("Model") as string;
                if (platform == AiPlatform.DeepSeek) return saved == AiPlatform.Pro ? saved : AiPlatform.Flash;
                return saved ?? platform.DefaultModel;
            }
        }

        internal void SaveModel(AiPlatform platform, string model) {
            string id = platform.ModelId(model);
            using (var store = Registry.CurrentUser.CreateSubKey(Profile(platform))) store.SetValue("Model", id);
        }
    }

    internal sealed class AiMessage {
        public string role { get; private set; }
        public string content { get; private set; }
        internal AiMessage(string role, string content) { this.role = role; this.content = content; }
    }

    internal sealed class AiChatClient {
        internal static readonly AiChatClient Shared = new AiChatClient(new HttpClient(new HttpClientHandler {
            AllowAutoRedirect = false, SslProtocols = SslProtocols.Tls12
        }) { Timeout = Timeout.InfiniteTimeSpan });
        readonly HttpClient client;
        readonly TimeSpan timeout;

        internal AiChatClient(HttpClient client, TimeSpan? timeout = null) {
            this.client = client;
            this.timeout = timeout ?? TimeSpan.FromMinutes(3);
        }

        sealed class Delta { public string content { get; set; } }
        sealed class Choice { public Delta delta { get; set; } public string finish_reason { get; set; } }
        sealed class Chunk { public Choice[] choices { get; set; } public object error { get; set; } public int? code { get; set; } }

        static string ServiceError(AiPlatform platform, int status) {
            string name = platform.Name;
            switch (status) {
                case 401: return name + "密钥无效或已过期，请在「设置」中更换该平台的密钥。";
                case 402: return name + "账户余额不足，请到对应平台查看余额。";
                case 403: return name + "账户或密钥没有访问该模型的权限，请检查模型权限和账户状态。";
                case 400: case 404: case 422:
                    if (platform == AiPlatform.SiliconFlow)
                        return "硅基流动未接受请求，请核对「模型广场」中的完整对话模型 ID 和输入长度（HTTP " + status + "）。";
                    return name + "未接受本次请求，请缩小选区、精简问题或开始新对话后重试。";
                case 429: return name + "请求过于频繁，请稍后重试。";
                case 503: case 504: return name + "服务繁忙或连接超时，请稍后重试。";
                default: return name + "请求失败（HTTP " + status + "），请稍后重试。";
            }
        }

        internal async Task<string> Answer(AiPlatform platform, string key, string model, IList<AiMessage> messages,
            Action<string> onText, CancellationToken token) {
            model = platform.ModelId(model);
            if (String.IsNullOrEmpty(key) || key.Any(c => c <= ' ' || c > '~'))
                throw new InvalidOperationException(platform.Name + "密钥格式有误，请在「设置」中重新保存。");
            if (messages.Sum(m => (long)m.content.Length) > 600000)
                throw new InvalidOperationException("本次对话内容较长，请缩短问题、缩小选区或点击「新对话」。");

            var json = new JavaScriptSerializer { MaxJsonLength = 8 * 1024 * 1024 };
            using (var request = new HttpRequestMessage(HttpMethod.Post, platform.Endpoint))
            using (var deadline = CancellationTokenSource.CreateLinkedTokenSource(token)) {
                deadline.CancelAfter(timeout);
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", key);
                request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("text/event-stream"));
                request.Content = new StringContent(json.Serialize(new { model = model, messages = messages, stream = true }),
                    Encoding.UTF8, "application/json");
                try {
                    using (var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, deadline.Token).ConfigureAwait(false)) {
                        if (!response.IsSuccessStatusCode) throw new InvalidOperationException(ServiceError(platform, (int)response.StatusCode));
                        using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                        using (deadline.Token.Register(stream.Dispose))
                        using (var reader = new StreamReader(stream, Encoding.UTF8)) {
                            var answer = new StringBuilder();
                            bool stopped = false;
                            string line;
                            while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null) {
                                deadline.Token.ThrowIfCancellationRequested();
                                if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                                string data = line.Substring(5).Trim();
                                if (data.Length == 0) continue;
                                if (data == "[DONE]") {
                                    if (answer.Length == 0) throw new InvalidOperationException(platform.Name + "返回了空回答，请重新提问。");
                                    return answer.ToString();
                                }
                                var chunk = json.Deserialize<Chunk>(data);
                                if (chunk == null || chunk.error != null || chunk.code.GetValueOrDefault() != 0)
                                    throw new InvalidOperationException(platform.Name + "生成回答时出错，请重试。");
                                if (chunk.choices == null || chunk.choices.Length == 0) continue;
                                var choice = chunk.choices[0];
                                if (choice.delta != null && !String.IsNullOrEmpty(choice.delta.content)) {
                                    answer.Append(choice.delta.content);
                                    onText(choice.delta.content);
                                }
                                if (choice.finish_reason == "stop") stopped = true;
                                else if (!String.IsNullOrEmpty(choice.finish_reason))
                                    throw new InvalidOperationException(choice.finish_reason == "length"
                                        ? "回答已达到模型输出上限，请缩小问题范围后重试。"
                                        : platform.Name + "提前结束了本次回答，请调整问题后重试。");
                            }
                            deadline.Token.ThrowIfCancellationRequested();
                            if (platform == AiPlatform.SiliconFlow && stopped && answer.Length > 0) return answer.ToString();
                            throw new IOException();
                        }
                    }
                } catch (Exception ex) {
                    token.ThrowIfCancellationRequested();
                    if (deadline.IsCancellationRequested || ex is OperationCanceledException)
                        throw new InvalidOperationException("连接" + platform.Name + "超时，请稍后重试。");
                    if (ex is InvalidOperationException) throw;
                    throw new InvalidOperationException("未收到完整的" + platform.Name + "回答，请检查网络连接后重试。", ex);
                }
            }
        }
    }
}
