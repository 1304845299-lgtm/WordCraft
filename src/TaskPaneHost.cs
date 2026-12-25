using System;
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

        public TaskPaneHost()
        {
            _host = new ElementHost();
            _host.Dock = DockStyle.Fill;
            Controls.Add(_host);
        }

        public void Initialize(WordService wordService)
        {
            _host.Child = new MainPanel(wordService);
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
