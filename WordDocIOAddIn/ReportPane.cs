// ReportPane.cs  --  a task pane with a read-only log. Word task panes belong to one window, so there is one per window.

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOAddIn
{
    public sealed class ReportControl : UserControl
    {
        private readonly TextBox _box = new TextBox
        {
            Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false,
            Dock = DockStyle.Fill, Font = new Font("Consolas", 9f), BackColor = SystemColors.Window
        };

        public ReportControl() { Controls.Add(_box); }

        public void Start(string title)
        {
            _box.Clear();
            Log(title);
        }

        public void Log(string line) { _box.AppendText(line + Environment.NewLine); }
    }

    internal sealed class ReportPanes
    {
        private readonly CustomTaskPaneCollection _panes;
        private readonly Dictionary<int, CustomTaskPane> _byWindow = new Dictionary<int, CustomTaskPane>();

        public ReportPanes(CustomTaskPaneCollection panes) { _panes = panes; }

        public ReportControl ForActiveWindow(Word.Application app)
        {
            Word.Window window = app.ActiveWindow;
            int key = window.Hwnd;
            CustomTaskPane pane;
            if (_byWindow.TryGetValue(key, out pane))
            {
                try
                {
                    pane.Visible = true;
                    return (ReportControl)pane.Control;
                }
                catch (Exception ex) when (ex is ObjectDisposedException || ex is COMException)
                {
                    _byWindow.Remove(key);      // its window was closed
                }
            }
            var control = new ReportControl();
            pane = _panes.Add(control, "Syncfusion Validator report", window);
            pane.Width = 420;
            pane.Visible = true;
            _byWindow[key] = pane;
            return control;
        }
    }
}
