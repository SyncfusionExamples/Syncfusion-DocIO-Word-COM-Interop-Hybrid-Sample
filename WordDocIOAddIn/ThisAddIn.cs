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
        }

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
