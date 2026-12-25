using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Office = Microsoft.Office.Core;

namespace WordCraft
{
    [ComVisible(true)]
    [Guid("9F4A1C22-7B58-4D13-8E61-4C2B9A0D3F11")]
    [ProgId("WordCraft.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public class Connect : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private object _application;
        private WordService _wordService;
        private Office.ICTPFactory _ctpFactory;
        private readonly Dictionary<int, Office.CustomTaskPane> _panesByHwnd = new Dictionary<int, Office.CustomTaskPane>();
        private Office.CustomTaskPane _fallbackPane;

        private static void Log(string msg)
        {
            try
            {
                string logPath = Path.Combine(Path.GetTempPath(), "WordCraft.log");
                File.AppendAllText(logPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff") + " " + msg + Environment.NewLine);
            }
            catch { }
        }

        public void OnConnection(
            object application,
            ext_ConnectMode connectMode,
            object addInInst,
            ref Array custom)
        {
            Log("OnConnection ENTER mode=" + connectMode);
            _application = application;
            _wordService = new WordService(application);
            Log("OnConnection OK");
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            Log("OnDisconnection mode=" + removeMode);
            _panesByHwnd.Clear();
            _fallbackPane = null;
            _ctpFactory = null;
            _wordService = null;
            _application = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnStartupComplete(ref Array custom)
        {
            Log("OnStartupComplete");
        }

        public void OnBeginShutdown(ref Array custom)
        {
            Log("OnBeginShutdown");
        }

        public string GetCustomUI(string ribbonId)
        {
            Log("GetCustomUI ribbonId=" + ribbonId);
            return RibbonMarkup.Xml;
        }

        private int TryGetWindowHwnd(object windowObj)
        {
            if (windowObj == null) return 0;
            try
            {
                return Convert.ToInt32(((dynamic)windowObj).Hwnd);
            }
            catch
            {
                return 0;
            }
        }

        private object GetTargetWindow(Office.IRibbonControl control)
        {
            if (control != null)
            {
                try
                {
                    object ctx = control.Context;
                    if (ctx != null && TryGetWindowHwnd(ctx) != 0)
                    {
                        return ctx;
                    }
                }
                catch { }
            }
            try
            {
                if (_application != null)
                {
                    dynamic app = _application;
                    if ((int)app.Windows.Count > 0)
                    {
                        object activeWin = app.ActiveWindow;
                        if (activeWin != null && TryGetWindowHwnd(activeWin) != 0)
                        {
                            return activeWin;
                        }
                    }
                }
            }
            catch { }
            return null;
        }

        private void PruneClosedPanes()
        {
            List<int> stale = new List<int>();
            foreach (KeyValuePair<int, Office.CustomTaskPane> kv in _panesByHwnd)
            {
                try
                {
                    object win = kv.Value.Window;
                    if (win == null || TryGetWindowHwnd(win) == 0)
                    {
                        stale.Add(kv.Key);
                    }
                }
                catch
                {
                    stale.Add(kv.Key);
                }
            }
            for (int i = 0; i < stale.Count; i++)
            {
                _panesByHwnd.Remove(stale[i]);
            }
        }

        private Office.CustomTaskPane CreatePaneForWindow(object windowObj)
        {
            if (_ctpFactory == null) return null;
            if (_wordService == null && _application != null)
            {
                _wordService = new WordService(_application);
            }

            object targetArg = windowObj != null ? windowObj : Type.Missing;
            Office.CustomTaskPane pane = _ctpFactory.CreateCTP("WordCraft.TaskPaneHost", "智排工作台 (WordCraft)", targetArg);
            pane.Width = 390;
            pane.Visible = true;

            int hwnd = TryGetWindowHwnd(windowObj);
            if (hwnd == 0)
            {
                try { hwnd = TryGetWindowHwnd(pane.Window); } catch { }
            }

            if (hwnd != 0)
            {
                _panesByHwnd[hwnd] = pane;
            }
            else
            {
                _fallbackPane = pane;
            }
            Log("TaskPane created for hwnd=" + hwnd + " and Visible=true");

            TaskPaneHost host = pane.ContentControl as TaskPaneHost;
            if (host != null && _wordService != null)
            {
                host.Initialize(_wordService);
                Log("TaskPaneHost initialized for hwnd=" + hwnd);
            }
            else
            {
                Log("WARNING: ContentControl cast returned null: " + (pane.ContentControl == null ? "null" : pane.ContentControl.GetType().FullName));
            }
            return pane;
        }

        public void CTPFactoryAvailable(Office.ICTPFactory ctpFactoryInst)
        {
            Log("CTPFactoryAvailable called");
            try
            {
                _ctpFactory = ctpFactoryInst;
                if (_wordService == null && _application != null)
                {
                    _wordService = new WordService(_application);
                }
                object win = GetTargetWindow(null);
                CreatePaneForWindow(win);
            }
            catch (Exception ex)
            {
                Log("ERROR CTPFactoryAvailable: " + ex.ToString());
                MessageBox.Show("初始化智排工作台侧边栏失败: " + ex.Message, "WordCraft", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // Ribbon callbacks
        public void OnToggleTaskPane(Office.IRibbonControl control)
        {
            try
            {
                PruneClosedPanes();
                object win = GetTargetWindow(control);
                int hwnd = TryGetWindowHwnd(win);

                if (hwnd != 0)
                {
                    if (_fallbackPane != null)
                    {
                        try
                        {
                            int fbHwnd = TryGetWindowHwnd(_fallbackPane.Window);
                            if (fbHwnd != 0)
                            {
                                _panesByHwnd[fbHwnd] = _fallbackPane;
                                _fallbackPane = null;
                            }
                        }
                        catch
                        {
                            _fallbackPane = null;
                        }
                    }

                    Office.CustomTaskPane pane;
                    if (_panesByHwnd.TryGetValue(hwnd, out pane))
                    {
                        try
                        {
                            pane.Visible = !pane.Visible;
                            Log("OnToggleTaskPane hwnd=" + hwnd + " Visible=" + pane.Visible);
                            return;
                        }
                        catch (Exception innerEx)
                        {
                            Log("Stale pane for hwnd=" + hwnd + ", recreating: " + innerEx.Message);
                            _panesByHwnd.Remove(hwnd);
                        }
                    }
                    CreatePaneForWindow(win);
                    return;
                }

                if (_fallbackPane != null)
                {
                    _fallbackPane.Visible = !_fallbackPane.Visible;
                    Log("OnToggleTaskPane fallback Visible=" + _fallbackPane.Visible);
                }
                else if (_ctpFactory != null)
                {
                    CreatePaneForWindow(null);
                }
                else
                {
                    Log("OnToggleTaskPane _ctpFactory is null");
                }
            }
            catch (Exception ex)
            {
                Log("ERROR OnToggleTaskPane: " + ex.Message);
                MessageBox.Show("切换侧边栏失败: " + ex.Message, "WordCraft");
            }
        }

        public void OnQuickAcademicBody(Office.IRibbonControl control)
        {
            try
            {
                if (_wordService != null)
                {
                    _wordService.ApplyStyleRuleToSelection(TemplateParser.GetBuiltInTemplates()[0].Body, false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("套用论文正文失败: " + ex.Message, "WordCraft");
            }
        }

        public void OnQuickThreeLineTable(Office.IRibbonControl control)
        {
            try
            {
                if (_wordService != null)
                {
                    _wordService.ConvertCurrentTableToThreeLine(false);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("转换三线表失败: " + ex.Message, "WordCraft");
            }
        }

        public void OnQuickUpdateFields(Office.IRibbonControl control)
        {
            try
            {
                if (_wordService != null)
                {
                    _wordService.UpdateAllFieldsAndToc();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("刷新目录/域失败: " + ex.Message, "WordCraft");
            }
        }

        public void OnQuickExportPdf(Office.IRibbonControl control)
        {
            try
            {
                if (_wordService != null)
                {
                    string pdf = _wordService.ExportSameDirPdf();
                    MessageBox.Show("已导出 PDF 至:\n" + pdf, "WordCraft", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("导出 PDF 失败: " + ex.Message, "WordCraft");
            }
        }
    }
}
