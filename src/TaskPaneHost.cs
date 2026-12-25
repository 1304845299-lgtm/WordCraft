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
    }
}
