// Title: How to enable BackgroundRefresh for a WebQueryConnection in Aspose.Cells for .NET to prevent UI blocking
// Common Searches: Aspose.Cells set BackgroundRefresh true on WebQueryConnection C# example | Refresh Excel web query in background using Aspose.Cells .NET | Avoid UI freeze when refreshing external web query with Aspose.Cells | Enable asynchronous refresh for web query connections in Aspose.Cells | C# code to turn on background refresh for a web query in an Excel workbook
// Tags: WebQueryConnection BackgroundRefresh property | Aspose.Cells external data connection background refresh | asynchronous workbook refresh Aspose.Cells | C# enable background refresh Excel web query | Task.Run RefreshAll Aspose.Cells

using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace WebQueryBackgroundRefreshDemo
{
    // The sample loads or creates an Excel workbook, accesses its first external connection, confirms it is a WebQueryConnection, sets the BackgroundRefresh flag to true, saves the workbook, then refreshes all connections on a background thread using Task.Run to avoid blocking the UI, and finally saves the refreshed data.
    class Program
    {
        // Path to the workbook that will contain the web query connection.
        // Adjust this path as needed for your environment.
        private const string WorkbookPath = "WebQueryDemo.xlsx";

        static async Task Main(string[] args)
        {
            try
            {
                // Ensure the license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load an existing workbook or create a new one.
                Workbook workbook = File.Exists(WorkbookPath)
                    ? new Workbook(WorkbookPath)
                    : CreateWorkbookWithWebQuery();

                // Verify that at least one external connection exists.
                if (workbook.DataConnections.Count == 0)
                {
                    Console.WriteLine("No external connections found in the workbook.");
                    return;
                }

                // Retrieve the first connection and ensure it is a WebQueryConnection.
                ExternalConnection extConn = workbook.DataConnections[0];
                if (!(extConn is WebQueryConnection webQuery))
                {
                    Console.WriteLine($"The first connection is not a WebQueryConnection (type: {extConn.GetType().FullName}).");
                    return;
                }

                // Enable background refresh.
                Console.WriteLine($"Initial BackgroundRefresh value: {webQuery.BackgroundRefresh}");
                webQuery.BackgroundRefresh = true;
                Console.WriteLine($"BackgroundRefresh set to: {webQuery.BackgroundRefresh}");

                // Save the workbook with the updated setting.
                workbook.Save(WorkbookPath);
                Console.WriteLine($"Workbook saved with BackgroundRefresh enabled: {WorkbookPath}");

                // Refresh the connection asynchronously to demonstrate non‑blocking behavior.
                Console.WriteLine("Starting asynchronous refresh of the web query connection...");
                await RefreshWorkbookAsync(workbook);
                Console.WriteLine("Asynchronous refresh completed.");

                // Save the refreshed data.
                workbook.Save(WorkbookPath);
                Console.WriteLine($"Workbook saved after refresh: {WorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateWorkbookWithWebQuery()
        {
            // Create an empty workbook.
            Workbook wb = new Workbook();

            // Add a new WebQueryConnection via the DataConnections collection.
            // The collection creates a placeholder connection that we can configure.
            WebQueryConnection wqc = (WebQueryConnection)wb.DataConnections[wb.DataConnections.Count];
            wqc.Url = "https://www.w3schools.com/html/html_tables.asp"; // Example page with an HTML table.
            wqc.IsHtmlTables = true;          // Retrieve HTML tables only.
            wqc.IsTextDates = true;           // Treat text that looks like dates as dates.
            wqc.HtmlFormat = HtmlFormatHandlingType.All; // Retrieve all tables.

            // Optionally give the connection a friendly description.
            wqc.ConnectionDescription = "Sample web query retrieving HTML tables from w3schools.";

            // Save the newly created workbook so that the connection persists.
            wb.Save(WorkbookPath);
            Console.WriteLine($"Created new workbook with a WebQueryConnection: {WorkbookPath}");

            return wb;
        }

        /// <param name="workbook">The workbook whose connections should be refreshed.</param>
        private static Task RefreshWorkbookAsync(Workbook workbook)
        {
            // Aspose.Cells does not provide an explicit async API, so we off‑load the
            // synchronous RefreshAll call to a background thread using Task.Run.
            return Task.Run(() =>
            {
                try
                {
                    // Refresh all external connections (including the web query).
                    workbook.RefreshAll();
                }
                catch (Exception ex)
                {
                    // Propagate the exception to be handled by the caller.
                    throw new InvalidOperationException("Failed to refresh workbook connections.", ex);
                }
            });
        }
    }
}
