// Title: How to create a WebQueryConnection, set its URL and HTML table options, and add it to a workbook’s DataConnections collection using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create WebQueryConnection and specify target URL | set IsHtmlTables and IsTextDates properties for a web query in Aspose.Cells | add external web query to workbook DataConnections collection programmatically | save workbook with embedded WebQueryConnection using Aspose.Cells .NET | refresh HTML table data from a URL in an Excel file via Aspose.Cells
// Tags: create WebQueryConnection Aspose.Cells | set WebQueryConnection URL .NET | enable HTML table extraction Aspose.Cells | configure IsTextDates property Aspose.Cells | add external connection to workbook DataConnections | save workbook with embedded web query Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsWebQueryDemo
{
    // The example demonstrates how to instantiate a WebQueryConnection via the workbook's DataConnections collection, assign a source URL, enable HTML table extraction and treat dates as text, provide a description, and then save the workbook with the web query embedded for later refresh.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "WebQueryConnectionDemo.xlsx";

            try
            {
                // Create a new, empty workbook
                Workbook workbook = new Workbook();

                // Access the collection that holds external data connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // The collection's indexer creates a new connection when the index equals Count.
                // Cast the newly created connection to WebQueryConnection.
                WebQueryConnection webQuery = (WebQueryConnection)connections[connections.Count];

                // Set the target URL for the web query.
                // Replace this URL with the actual source you need.
                webQuery.Url = "https://example.com/data.html";

                // Optional: configure how the web query parses the HTML.
                // For example, retrieve only HTML tables and treat dates as text.
                webQuery.IsHtmlTables = true;
                webQuery.IsTextDates = true;

                // Optional: give the connection a friendly description.
                webQuery.ConnectionDescription = "Sample web query pulling HTML table data";

                // Save the workbook. The connection is now part of the workbook and can be refreshed later.
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Web query connection URL: {webQuery.Url}");
                Console.WriteLine($"IsHtmlTables: {webQuery.IsHtmlTables}");
                Console.WriteLine($"IsTextDates: {webQuery.IsTextDates}");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during creation or saving.
                Console.WriteLine("An error occurred while creating the WebQuery connection:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
