using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;

namespace WordCraft
{
    [ComVisible(true)]
    [Guid("6E2B8F14-3C91-4A72-9D4E-1F8B2C5A7E01")]
    [ProgId("WordCraft.TaskPaneHost")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class TaskPaneHost : UserControl
    {
        private readonly ElementHost _host;
        private Label _loadingLabel;
        private Timer _mountTimer;
        private WordService _pendingWord;
        private bool _mounted;

        public TaskPaneHost()
        {
            BackColor = Color.FromArgb(241, 245, 249);
            _loadingLabel = new Label
            {
                Text = "正在加载智排工作台…",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter,
                ForeColor = Color.FromArgb(100, 116, 139),
                Font = new Font("Microsoft YaHei UI", 9.5f)
            };
            _host = new ElementHost
            {
                Dock = DockStyle.Fill,
                Visible = false
            };
            Controls.Add(_host);
            Controls.Add(_loadingLabel);
        }

        public void Initialize(WordService wordService)
        {
            if (_mounted) return;
            _pendingWord = wordService;
            StopMountTimer();
            _mountTimer = new Timer();
            _mountTimer.Interval = 150;
            _mountTimer.Tick += OnMountTimerTick;
            _mountTimer.Start();
        }

        private void OnMountTimerTick(object sender, EventArgs e)
        {
            StopMountTimer();
            if (_mounted || IsDisposed || _pendingWord == null) return;
            try
            {
                _mounted = true;
                _host.Child = new MainPanel(_pendingWord);
                _host.Visible = true;
                _loadingLabel.Visible = false;
            }
            catch
            {
                _mounted = false;
            }
        }

        private void StopMountTimer()
        {
            if (_mountTimer != null)
            {
                try { _mountTimer.Stop(); } catch { }
                try { _mountTimer.Tick -= OnMountTimerTick; } catch { }
                try { _mountTimer.Dispose(); } catch { }
                _mountTimer = null;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                StopMountTimer();
            }
            base.Dispose(disposing);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            InteractiveMathEditor ed = System.Windows.Input.Keyboard.FocusedElement as InteractiveMathEditor;
            if (ed != null)
            {
                if (keyData == (Keys.Control | Keys.Z)) { ed.Undo(); return true; }
                if (keyData == (Keys.Control | Keys.Y) || keyData == (Keys.Control | Keys.Shift | Keys.Z)) { ed.Redo(); return true; }
                if (keyData == Keys.Back) { ed.Backspace(); return true; }
                if (keyData == Keys.Delete) { ed.DeleteForward(); return true; }
                if (keyData == Keys.Left) { ed.MoveLeft(); return true; }
                if (keyData == Keys.Right) { ed.MoveRight(); return true; }
                if (keyData == Keys.Up) { ed.MoveUp(); return true; }
                if (keyData == Keys.Down) { ed.MoveDown(); return true; }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}
