// Ribbon.cs  --  the "DocIO Hybrid" ribbon tab: Preview (dry run), Apply and Create sample.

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
      <tab id='tabDocIO' label='DocIO Hybrid'>
        <group id='grpFormat' label='Standardize formatting'>
          <button id='btnPreview' label='Preview' size='large' imageMso='FilePrintPreview' onAction='OnPreview' getEnabled='GetEnabled'
                  screentip='Lists what would change. Nothing is modified.' />
          <button id='btnApply' label='Apply' size='large' imageMso='FormatPainter' onAction='OnApply' getEnabled='GetEnabled'
                  screentip='Applies the rules in one Undo step, then verifies the result.' />
        </group>
        <group id='grpDemo' label='Demo'>
          <button id='btnSample' label='Create sample' size='large' imageMso='FileNew' onAction='OnSample' getEnabled='GetEnabled' />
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

        public void OnSample(Office.IRibbonControl control)
        {
            try { SampleDoc.Create(Globals.ThisAddIn.Application); }
            catch (Exception ex) { MessageBox.Show("Could not create the sample: " + ex.Message, "DocIO Hybrid"); }
        }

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
                if (app.Documents.Count == 0) { MessageBox.Show("Open a document first.", "DocIO Hybrid"); return; }

                Word.Document doc = app.ActiveDocument;
                ReportControl report = Globals.ThisAddIn.Reports.ForActiveWindow(app);
                report.Start((apply ? "Apply: " : "Preview: ") + doc.Name);
                await Workflow.RunAsync(app, doc, apply, report.Log);
            }
            catch (Exception ex)
            {
                // An exception that leaves an async void method would take down the add-in.
                MessageBox.Show("The run failed: " + ex.Message, "DocIO Hybrid", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
