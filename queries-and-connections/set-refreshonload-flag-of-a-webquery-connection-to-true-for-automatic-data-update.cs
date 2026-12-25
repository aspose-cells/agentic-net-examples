using System;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new empty workbook
            Workbook workbook = new Workbook();

            // Parameters for the web query
            string url = "https://example.com/data.html";
            bool isHtmlTables = true;   // Retrieve data from HTML tables
            bool isTextDates = false;   // Do not treat text as dates
            HtmlFormatHandlingType htmlFormat = HtmlFormatHandlingType.All; // Retrieve all HTML formats

            // Obtain a new WebQueryConnection from the workbook's DataConnections collection
            int newConnIndex = workbook.DataConnections.Count;
            WebQueryConnection webQuery = (WebQueryConnection)workbook.DataConnections[newConnIndex];

            // Configure the web query connection
            webQuery.Url = url;
            webQuery.IsHtmlTables = isHtmlTables;
            webQuery.IsTextDates = isTextDates;
            webQuery.HtmlFormat = htmlFormat;
            webQuery.RefreshOnLoad = true;          // Refresh automatically when the workbook opens
            webQuery.BackgroundRefresh = false;     // Optional: set background refresh behavior

            // Output connection details for verification
            Console.WriteLine("WebQueryConnection created:");
            Console.WriteLine($"  URL               : {webQuery.Url}");
            Console.WriteLine($"  RefreshOnLoad     : {webQuery.RefreshOnLoad}");
            Console.WriteLine($"  BackgroundRefresh : {webQuery.BackgroundRefresh}");

            // Save the workbook
            string outputPath = "WebQueryRefreshOnLoadDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Report any errors
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}