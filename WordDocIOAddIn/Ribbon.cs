// Ribbon.cs  --  the "Syncfusion Validator" ribbon tab: Validate (dry run) and Apply rules.

using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using WordDocIOConsole;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocIOAddIn
{
    [ComVisible(true)]
    public class Ribbon : Office.IRibbonExtensibility
    {
        private Office.IRibbonUI _ui;
        private bool _busy;          // one run at a time: the analyzer keeps static state, and two runs would edit the same document

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='OnLoad'>
  <ribbon>
    <tabs>
      <tab id='tabDocIO' label='Syncfusion Validator'>
        <group id='grpFormat' label='Standardize formatting'>
          <button id='btnPreview' label='Validate' size='large' imageMso='FilePrintPreview' onAction='OnPreview' getEnabled='GetEnabled'
                  screentip='Lists what would change. Nothing is modified.' />
          <button id='btnApply' label='Apply rules' size='large' imageMso='FormatPainter' onAction='OnApply' getEnabled='GetEnabled'
                  screentip='Applies the rules in one Undo step, then verifies the result.' />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
        }

        public void OnLoad(Office.IRibbonUI ui) { _ui = ui; }

        public bool GetEnabled(Office.IRibbonControl control) { return !_busy; }

        public void OnPreview(Office.IRibbonControl control) { Run(false); }

        public void OnApply(Office.IRibbonControl control) { Run(true); }

        private async void Run(bool apply)
        {
            if (_busy) return;
            SetBusy(true);
            try
            {
                // A ribbon callback can arrive without a synchronization context. Without one, the code after
                // "await" would continue on a worker thread and call Word from the wrong thread.
                if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext))
                    SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());

                Word.Application app = Globals.ThisAddIn.Application;
                if (app.Documents.Count == 0) { MessageBox.Show("Open a document first.", "Syncfusion Validator"); return; }

                Word.Document doc = app.ActiveDocument;
                ReportControl report = Globals.ThisAddIn.Reports.ForActiveWindow(app);
                report.Start((apply ? "Apply rules: " : "Validate: ") + doc.Name);
                await Workflow.RunAsync(app, doc, apply, report.Log);
            }
            catch (Exception ex)
            {
                // An exception that leaves an async void method would take down the add-in.
                MessageBox.Show("The run failed: " + ex.Message, "Syncfusion Validator", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                SetBusy(false);
            }
        }

        private void SetBusy(bool busy)
        {
            _busy = busy;
            if (_ui != null) _ui.Invalidate();
        }
    }
}
