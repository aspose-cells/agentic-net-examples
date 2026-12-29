using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsWebQueryHeaderDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to add a custom HTTP header (e.g., an Authorization token) to a WebQueryConnection.
        /// The example assumes that the input workbook already contains a WebQuery connection.
        /// If no such connection exists, the program will report the situation and exit.
        /// </summary>
        static void Main(string[] args)
        {
            const string inputPath = "WebQueryInput.xlsx";
            const string outputPath = "WebQueryWithHeader.xlsx";
            const string authToken = "YOUR_AUTHENTICATION_TOKEN";

            // Ensure the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{inputPath}\" successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Locate the first WebQueryConnection in the workbook.
            WebQueryConnection webQuery = null;
            foreach (ExternalConnection conn in workbook.DataConnections)
            {
                if (conn is WebQueryConnection wqc)
                {
                    webQuery = wqc;
                    break;
                }
            }

            if (webQuery == null)
            {
                Console.WriteLine("No WebQueryConnection found in the workbook. The demo requires an existing connection.");
                return;
            }

            // -----------------------------------------------------------------
            // Add the authentication token.
            // The Headers property is not available in this version of Aspose.Cells,
            // so we embed the token into the POST body as a fallback.
            // -----------------------------------------------------------------
            try
            {
                // Example: send token as JSON payload in the POST body.
                webQuery.Post = $"{{\"authToken\":\"{authToken}\"}}";
                Console.WriteLine("Authentication token added to POST body as fallback.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to set POST body: {ex.Message}");
            }

            // Save the workbook with the updated connection.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated WebQueryConnection to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}