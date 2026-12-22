// ThisAddIn.cs  --  add-in entry point. The workflow itself is in Workflow.cs, the buttons in Ribbon.cs.

using Office = Microsoft.Office.Core;

namespace WordDocIOAddIn
{
    public partial class ThisAddIn
    {
        internal ReportPanes Reports;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            // Register your Syncfusion license key here, before the first DocIO call:
            // Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("YOUR-KEY");
            Reports = new ReportPanes(CustomTaskPanes);
#if DEBUG
            OpenTestDocument();
#endif
        }

#if DEBUG
        // Opens the test catalogue when Word is started by F5. The debugger check keeps it out of your normal Word
        // sessions, where the registered add-in also loads. The build copies the document next to the add-in, so
        // saving in Word changes that copy, not the one in the repository.
        private void OpenTestDocument()
        {
            if (!System.Diagnostics.Debugger.IsAttached) return;

            // CodeBase is the build folder; Location can point to a shadow-copy cache.
            string folder = System.IO.Path.GetDirectoryName(new System.Uri(GetType().Assembly.CodeBase).LocalPath);
            string path = System.IO.Path.Combine(folder, "AdventureWorks_ProductCatalog.docx");
            if (!System.IO.File.Exists(path)) return;

            try { Application.Documents.Open(path); }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                System.Diagnostics.Debug.WriteLine("Could not open the test document: " + ex.Message);
            }
        }
#endif

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        protected override Office.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
