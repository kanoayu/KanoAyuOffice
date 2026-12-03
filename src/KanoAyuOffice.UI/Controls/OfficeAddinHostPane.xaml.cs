using System;
using System.IO;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using KanoAyuOffice.Core.Addins;
using Microsoft.Web.WebView2.Core;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// WebView2-based host panel executing standard Microsoft Office Web Add-ins (manifest.xml + Office.js RPC bridge).
/// </summary>
public partial class OfficeAddinHostPane : UserControl
{
    private IOfficeAddinBridge? _bridge;
    private OfficeAddinEntry? _currentEntry;
    private string? _pendingFunctionCall;
    private bool _coreInitialized;

    public event EventHandler? CloseRequested;

    public OfficeAddinHostPane()
    {
        InitializeComponent();
    }

    public void AttachBridge(IOfficeAddinBridge bridge)
    {
        _bridge = bridge;
    }

    public async Task LoadAddinAsync(OfficeAddinEntry entry, OfficeAddinCommandModel? command = null)
    {
        _currentEntry = entry;
        AddinTitleText.Text = entry.Name;
        AddinSubText.Text = string.IsNullOrEmpty(entry.Provider) ? "Office Web Add-in" : entry.Provider;

        string targetUrl = command != null && !string.IsNullOrWhiteSpace(command.TaskpaneUrl)
            ? command.TaskpaneUrl
            : (!string.IsNullOrWhiteSpace(entry.StartUrl) ? entry.StartUrl : entry.FunctionFileUrl);

        _pendingFunctionCall = command?.ActionKind == OfficeCommandActionKind.ExecuteFunction
            ? command.FunctionName
            : null;
        if (!string.IsNullOrEmpty(_pendingFunctionCall) && !string.IsNullOrWhiteSpace(entry.FunctionFileUrl))
        {
            targetUrl = entry.FunctionFileUrl;
        }

        OfficeAddinCommandModel? execCmd = entry.Commands.Find(c => c.ActionKind == OfficeCommandActionKind.ExecuteFunction);
        RunActionBtn.Visibility = execCmd != null ? Visibility.Visible : Visibility.Collapsed;
        RunActionBtn.Tag = execCmd;

        try
        {
            await EnsureWebViewReadyAsync();
            string resolvedUrl = ResolveTargetUrl(entry, targetUrl);
            HostStatusText.Text = resolvedUrl;
            FallbackText.Visibility = Visibility.Collapsed;
            AddinWebView.Visibility = Visibility.Visible;
            AddinWebView.CoreWebView2.Navigate(resolvedUrl);
        }
        catch (Exception ex)
        {
            AddinWebView.Visibility = Visibility.Collapsed;
            FallbackText.Visibility = Visibility.Visible;
            FallbackText.Text = $"WebView2 アドインの初期化に失敗しました:\n{ex.Message}";
            HostStatusText.Text = "初期化エラー";
        }
    }

    private async Task EnsureWebViewReadyAsync()
    {
        if (_coreInitialized && AddinWebView.CoreWebView2 != null) return;

        string userDataDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "KanoAyuOffice",
            "WebView2");
        Directory.CreateDirectory(userDataDir);

        CoreWebView2Environment env = await CoreWebView2Environment.CreateAsync(null, userDataDir);
        await AddinWebView.EnsureCoreWebView2Async(env);

        CoreWebView2 core = AddinWebView.CoreWebView2 ?? throw new InvalidOperationException("CoreWebView2 initialization failed.");
        core.ServerCertificateErrorDetected += (_, e) =>
        {
            if (e.RequestUri.StartsWith("https://localhost", StringComparison.OrdinalIgnoreCase) ||
                e.RequestUri.StartsWith("https://127.0.0.1", StringComparison.OrdinalIgnoreCase))
            {
                e.Action = CoreWebView2ServerCertificateErrorAction.AlwaysAllow;
            }
        };

        core.AddWebResourceRequestedFilter("https://appsforoffice.microsoft.com/lib/*", CoreWebView2WebResourceContext.All);
        core.WebResourceRequested += (_, e) =>
        {
            string shimJs = BuildOfficeJsShim(_bridge?.HostKind ?? OfficeHostKind.Word);
            var ms = new MemoryStream(Encoding.UTF8.GetBytes(shimJs));
            e.Response = core.Environment.CreateWebResourceResponse(ms, 200, "OK", "Content-Type: application/javascript; charset=utf-8");
        };

        core.WebMessageReceived += OnWebMessageReceived;
        core.NavigationCompleted += OnNavigationCompleted;
        await core.AddScriptToExecuteOnDocumentCreatedAsync(BuildOfficeJsShim(_bridge?.HostKind ?? OfficeHostKind.Word));

        _coreInitialized = true;
    }

    private async void OnNavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
    {
        if (!e.IsSuccess)
        {
            HostStatusText.Text = $"接続エラー ({e.WebErrorStatus})";
            return;
        }

        if (!string.IsNullOrEmpty(_pendingFunctionCall) && AddinWebView.CoreWebView2 != null)
        {
            string fn = _pendingFunctionCall.Replace("'", "\\'");
            _pendingFunctionCall = null;
            await AddinWebView.CoreWebView2.ExecuteScriptAsync($"window.__kanoAyuRunAction('{fn}');");
            HostStatusText.Text = $"実行完了: {fn}";
        }
        else
        {
            HostStatusText.Text = "アドイン接続中 (Office.js Ready)";
        }
    }

    private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        if (_bridge == null || AddinWebView.CoreWebView2 == null) return;

        try
        {
            using var doc = JsonDocument.Parse(e.WebMessageAsJson);
            JsonElement root = doc.RootElement;
            int callId = root.GetProperty("id").GetInt32();
            string method = root.GetProperty("method").GetString() ?? string.Empty;
            JsonElement args = root.TryGetProperty("args", out var aEl) ? aEl : default;

            object? result = await _bridge.HandleRpcAsync(method, args);
            string jsonResult = JsonSerializer.Serialize(result);
            await AddinWebView.CoreWebView2.ExecuteScriptAsync($"window.__kanoAyuResolve({callId}, {jsonResult});");
        }
        catch (Exception ex)
        {
            System.Diagnostics.Debug.WriteLine("OfficeAddin RPC Error: " + ex.Message);
        }
    }

    private string ResolveTargetUrl(OfficeAddinEntry entry, string targetUrl)
    {
        if (string.IsNullOrWhiteSpace(targetUrl)) return "about:blank";
        if (File.Exists(targetUrl)) return new Uri(targetUrl).AbsoluteUri;

        if (!Uri.TryCreate(targetUrl, UriKind.Absolute, out Uri? uri)) return targetUrl;

        bool isLocalhost = uri.Host.Equals("localhost", StringComparison.OrdinalIgnoreCase) || uri.Host == "127.0.0.1";
        if (!isLocalhost || IsTcpPortOpen(uri.Host, uri.Port)) return targetUrl;

        string? manifestDir = Path.GetDirectoryName(entry.SourcePath);
        if (string.IsNullOrEmpty(manifestDir) || !Directory.Exists(manifestDir)) return targetUrl;

        string relPath = uri.AbsolutePath.TrimStart('/');
        string localCandidate = Path.Combine(manifestDir, relPath.Replace('/', Path.DirectorySeparatorChar));
        if (!File.Exists(localCandidate)) return targetUrl;

        AddinWebView.CoreWebView2.SetVirtualHostNameToFolderMapping(
            "kanoayu-addin.local",
            manifestDir,
            CoreWebView2HostResourceAccessKind.Allow);

        return $"https://kanoayu-addin.local/{relPath}";
    }

    private static bool IsTcpPortOpen(string host, int port)
    {
        try
        {
            using var client = new TcpClient();
            IAsyncResult ar = client.BeginConnect(host, port, null, null);
            bool ok = ar.AsyncWaitHandle.WaitOne(TimeSpan.FromMilliseconds(90));
            if (!ok) return false;
            client.EndConnect(ar);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private async void OnRunActionClick(object sender, RoutedEventArgs e)
    {
        if (_currentEntry == null || sender is not Button btn || btn.Tag is not OfficeAddinCommandModel cmd) return;
        await LoadAddinAsync(_currentEntry, cmd);
    }

    private void OnReloadClick(object sender, RoutedEventArgs e)
    {
        if (_coreInitialized) AddinWebView.CoreWebView2?.Reload();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => CloseRequested?.Invoke(this, EventArgs.Empty);

    private static string BuildOfficeJsShim(OfficeHostKind hostKind)
    {
        string hostName = hostKind.ToString();
        return $@"
(function() {{
  if (window.__kanoAyuShimInstalled) return;
  window.__kanoAyuShimInstalled = true;

  var nextCallId = 1;
  var pending = {{}};

  window.__kanoAyuResolve = function(id, payload) {{
    var p = pending[id];
    if (!p) return;
    delete pending[id];
    p.resolve(payload);
  }};

  function invokeHost(method, args) {{
    return new Promise(function(resolve) {{
      var id = nextCallId++;
      pending[id] = {{ resolve: resolve }};
      if (window.chrome && window.chrome.webview) {{
        window.chrome.webview.postMessage({{ id: id, method: method, args: args || {{}} }});
      }} else {{
        resolve({{}});
      }}
    }});
  }}

  function makeWordTarget(scope) {{
    var target = {{
      getHtml: function() {{
        var res = {{ value: '' }};
        target._queue.push(async function() {{
          var data = await invokeHost('word.getDocumentData', {{ scope: scope }});
          res.value = data.html || '';
        }});
        return res;
      }},
      insertText: function(text) {{
        target._queue.push(async function() {{
          await invokeHost('word.insertText', {{ text: text, scope: scope }});
        }});
      }},
      paragraphs: {{
        items: [],
        load: function() {{
          target._queue.push(async function() {{
            var data = await invokeHost('word.getDocumentData', {{ scope: scope }});
            target.paragraphs.items = data.paragraphs || [];
          }});
        }}
      }},
      _queue: []
    }};
    return target;
  }}

  window.Word = {{
    run: async function(callback) {{
      var bodyTarget = makeWordTarget('body');
      var selTarget = makeWordTarget('selection');
      bodyTarget.paragraphs._queue = bodyTarget._queue;
      selTarget.paragraphs._queue = selTarget._queue;
      var ctx = {{
        document: {{
          body: bodyTarget,
          getSelection: function() {{ return selTarget; }}
        }},
        sync: async function() {{
          var tasks = bodyTarget._queue.splice(0).concat(selTarget._queue.splice(0));
          for (var i = 0; i < tasks.length; i++) await tasks[i]();
        }}
      }};
      return await callback(ctx);
    }}
  }};

  function makeExcelRange(address) {{
    var queue = [];
    var rObj = {{
      address: address || '',
      values: [[]],
      formulas: [[]],
      format: {{ fill: {{ color: '' }} }},
      load: function() {{
        queue.push(async function() {{
          var d = await invokeHost('excel.getRange', {{ address: address }});
          rObj.values = d.values || [[]];
          rObj.formulas = d.formulas || [[]];
          rObj.address = d.address || address;
        }});
      }},
      _commit: async function() {{
        for (var i = 0; i < queue.length; i++) await queue[i]();
        queue = [];
        if (rObj._dirty) {{
          await invokeHost('excel.setRange', {{ address: address, values: rObj.values, fillColor: rObj.format.fill.color || null }});
          rObj._dirty = false;
        }}
      }},
      _dirty: false
    }};
    return new Proxy(rObj, {{
      set: function(t, prop, val) {{
        t[prop] = val;
        if (prop === 'values' || prop === 'formulas') t._dirty = true;
        return true;
      }}
    }});
  }}

  window.Excel = {{
    run: async function(callback) {{
      var tracked = [];
      var ctx = {{
        workbook: {{
          getSelectedRange: function() {{ var r = makeExcelRange(''); tracked.push(r); return r; }},
          worksheets: {{
            getActiveWorksheet: function() {{
              return {{ getRange: function(addr) {{ var r = makeExcelRange(addr); tracked.push(r); return r; }} }};
            }}
          }}
        }},
        sync: async function() {{
          for (var i = 0; i < tracked.length; i++) await tracked[i]._commit();
        }}
      }};
      return await callback(ctx);
    }}
  }};

  window.PowerPoint = {{
    run: async function(callback) {{
      var queue = [];
      var slidesObj = {{
        items: [],
        load: function() {{
          queue.push(async function() {{
            var d = await invokeHost('ppt.getSlides', {{}});
            slidesObj.items = d.slides || [];
          }});
        }},
        add: function(opts) {{
          queue.push(async function() {{
            await invokeHost('ppt.addSlide', opts || {{}});
          }});
        }}
      }};
      var ctx = {{
        presentation: {{ slides: slidesObj }},
        sync: async function() {{
          var items = queue.splice(0);
          for (var i = 0; i < items.length; i++) await items[i]();
        }}
      }};
      return await callback(ctx);
    }}
  }};

  var actionMap = {{}};
  var readyCallbacks = [];
  window.Office = {{
    HostType: {{ Word: 'Word', Excel: 'Excel', PowerPoint: 'PowerPoint' }},
    CoercionType: {{ Html: 'html', Text: 'text' }},
    InsertLocation: {{ Replace: 'Replace', Start: 'Start', End: 'End', Before: 'Before', After: 'After' }},
    onReady: function(cb) {{
      if (typeof cb === 'function') {{
        readyCallbacks.push(cb);
        if (document.readyState !== 'loading') setTimeout(function() {{ cb({{ host: '{hostName}', platform: 'PC' }}); }}, 10);
      }}
      return Promise.resolve({{ host: '{hostName}', platform: 'PC' }});
    }},
    initialize: function() {{}},
    actions: {{
      associate: function(name, fn) {{ actionMap[name] = fn; }}
    }},
    context: {{
      document: {{
        getSelectedDataAsync: function(coercion, cb) {{
          invokeHost('word.getDocumentData', {{ scope: 'selection' }}).then(function(d) {{
            if (cb) cb({{ status: 'succeeded', value: coercion === 'html' ? d.html : d.text }});
          }});
        }}
      }}
    }}
  }};

  window.__kanoAyuRunAction = function(name) {{
    var fn = actionMap[name];
    if (typeof fn === 'function') fn({{ completed: function() {{}} }});
  }};

  document.addEventListener('DOMContentLoaded', function() {{
    readyCallbacks.forEach(function(cb) {{ try {{ cb({{ host: '{hostName}', platform: 'PC' }}); }} catch (e) {{}} }});
  }});
}})();";
    }
}
