using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Extensibility;
using Microsoft.Win32;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LeanDesignTools
{
    [ComVisible(true)]
    [Guid("5B4630A0-E087-4E24-93B5-8A79B0E1B842")]
    [ProgId("LeanDesignTools.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class AddIn : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private readonly Dictionary<long, Office.CustomTaskPane> _taskPanes = new Dictionary<long, Office.CustomTaskPane>();
        private bool _creatingPane;
        private PowerPoint.Application _powerPoint;
        private Office.ICTPFactory _ctpFactory;
        private Office.IRibbonUI _ribbon;
        private const string SettingsPath = @"Software\LeanDesignTools";

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            _powerPoint = (PowerPoint.Application)application;
            DesignPane.PowerPoint = _powerPoint;
            _powerPoint.WindowActivate += OnWindowActivate;
            _powerPoint.WindowDeactivate += OnWindowDeactivate;
        }

        public void CTPFactoryAvailable(Office.ICTPFactory ctpFactoryInst)
        {
            _ctpFactory = ctpFactoryInst;
            if (ReadPaneVisible())
            {
                try { SetPaneVisible(true); }
                catch { }
            }
        }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='RibbonLoaded'>
  <ribbon><tabs><tab id='LeanDesignToolsTab' label='设计工具'>
    <group id='LeanDesignToolsGroup' label='设计'>
      <toggleButton id='LeanDesignToolsToggle' label='设计工具' size='large' imageMso='ObjectAlignDialog'
                    onAction='TogglePane' getPressed='GetPanePressed'/>
    </group>
  </tab></tabs></ribbon>
</customUI>";
        }

        public void RibbonLoaded(Office.IRibbonUI ribbonUi) => _ribbon = ribbonUi;

        public void TogglePane(Office.IRibbonControl control, bool pressed)
        {
            try
            {
                SetPaneVisible(pressed);
                SavePaneVisible(pressed);
            }
            catch (Exception ex) { DesignPane.ShowError("创建设计工具窗格失败", ex); }
        }

        public bool GetPanePressed(Office.IRibbonControl control)
        {
            try
            {
                var pane = GetPane(ActiveWindow(), false);
                return pane != null && pane.Visible;
            }
            catch { return false; }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            try
            {
                var pane = GetPane(ActiveWindow(), false);
                if (pane != null) SavePaneVisible(pane.Visible);
            }
            catch { }
            try
            {
                if (_powerPoint != null)
                {
                    _powerPoint.WindowActivate -= OnWindowActivate;
                    _powerPoint.WindowDeactivate -= OnWindowDeactivate;
                }
            }
            catch { }
            foreach (var pane in new List<Office.CustomTaskPane>(_taskPanes.Values))
                try { pane.Delete(); } catch { }
            _taskPanes.Clear();
            _powerPoint = null;
            _ctpFactory = null;
            _ribbon = null;
            DesignPane.PowerPoint = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        private void OnWindowDeactivate(PowerPoint.Presentation presentation, PowerPoint.DocumentWindow window)
        {
            try { (GetPane(window, false)?.ContentControl as DesignPane)?.CancelBrushModes(); }
            catch (COMException) { }
            catch (InvalidOperationException) { }
        }

        private void OnWindowActivate(PowerPoint.Presentation presentation, PowerPoint.DocumentWindow window)
        {
            if (_ctpFactory == null || !ReadPaneVisible()) return;
            try { SetPaneVisible(true, window); }
            catch { }
        }

        private void SetPaneVisible(bool visible, PowerPoint.DocumentWindow window = null)
        {
            var pane = GetPane(window ?? ActiveWindow(), visible);
            if (pane != null) pane.Visible = visible;
            _ribbon?.InvalidateControl("LeanDesignToolsToggle");
        }

        private Office.CustomTaskPane GetPane(PowerPoint.DocumentWindow window, bool create)
        {
            var key = WindowKey(window);
            if (_taskPanes.TryGetValue(key, out var existing)) return existing;
            if (!create || _creatingPane) return null;
            if (_ctpFactory == null) throw new InvalidOperationException("PowerPoint 尚未提供任务窗格服务。");

            _creatingPane = true;
            Office.CustomTaskPane pane = null;
            try
            {
                // CreateCTP may re-enter ribbon/window callbacks before it returns.
                pane = _ctpFactory.CreateCTP("LeanDesignTools.Pane", "设计工具\u200B", window);
                _taskPanes[key] = pane;
                if (pane.ContentControl is DesignPane control)
                {
                    pane.VisibleStateChange += changed =>
                    {
                        try { if (!changed.Visible) control.CancelBrushModes(); }
                        catch (COMException) { }
                    };
                    control.Disposed += (s, e) =>
                    {
                        if (_taskPanes.TryGetValue(key, out var current) && ReferenceEquals(current, pane))
                        {
                            _taskPanes.Remove(key);
                            try { pane.Delete(); } catch { }
                        }
                    };
                }
                pane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                pane.Width = 205;
                return pane;
            }
            catch
            {
                // Delete partial creations before allowing a later retry.
                try { pane?.Delete(); } catch { }
                _taskPanes.Remove(key);
                throw;
            }
            finally { _creatingPane = false; }
        }

        private PowerPoint.DocumentWindow ActiveWindow()
        {
            var window = _powerPoint?.ActiveWindow;
            if (window == null) throw new InvalidOperationException("PowerPoint 当前没有活动窗口。");
            return window;
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr window, uint flags);

        private static long WindowKey(PowerPoint.DocumentWindow window)
        {
            // The outer Office window survives Save As and replacement of its last document.
            var root = GetAncestor(new IntPtr(window.HWND), 2);
            if (root == IntPtr.Zero) throw new InvalidOperationException("PowerPoint 窗口尚未就绪。");
            return root.ToInt64();
        }

        private static bool ReadPaneVisible()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(SettingsPath))
                    return key?.GetValue("PaneVisible") is int value ? value != 0 : true;
            }
            catch { return true; }
        }

        private static void SavePaneVisible(bool visible)
        {
            try
            {
                using (var key = Registry.CurrentUser.CreateSubKey(SettingsPath))
                    key?.SetValue("PaneVisible", visible ? 1 : 0, RegistryValueKind.DWord);
            }
            catch { }
        }
    }
}
