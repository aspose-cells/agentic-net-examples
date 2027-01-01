using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace AsposeCellsQueryTableBackgroundRefresh
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that already contains a query table.
            const string workbookPath = "QueryTableSample.xlsx";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a new one.
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{workbookPath}\" ({ex.Message}). Creating a new workbook.");
                    workbook = new Workbook();
                }
            }
            else
            {
                Console.WriteLine($"File \"{workbookPath}\" not found. Creating a new workbook.");
                workbook = new Workbook();
            }

            // Get the first worksheet (creates one if the workbook is empty)
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Locate a QueryTable in the worksheet.
            // ------------------------------------------------------------
            if (worksheet.QueryTables.Count == 0)
            {
                Console.WriteLine("No QueryTables found in the worksheet. The demo will only show how to set the BackgroundRefresh property on an existing ExternalConnection.");
                Console.WriteLine("If you have a workbook with a QueryTable, place it in the same folder and name it \"QueryTableSample.xlsx\".");
            }
            else
            {
                // Get the first QueryTable
                QueryTable queryTable = worksheet.QueryTables[0];

                // ------------------------------------------------------------
                // 2. Access the ExternalConnection that the QueryTable uses.
                // ------------------------------------------------------------
                ExternalConnection externalConnection = queryTable.ExternalConnection;

                if (externalConnection == null)
                {
                    Console.WriteLine("The QueryTable does not have an associated ExternalConnection. Nothing to modify.");
                }
                else
                {
                    // ------------------------------------------------------------
                    // 3. Set BackgroundRefresh to false to enforce synchronous refresh.
                    // ------------------------------------------------------------
                    try
                    {
                        Console.WriteLine($"Initial BackgroundRefresh value: {externalConnection.BackgroundRefresh}");
                        externalConnection.BackgroundRefresh = false;
                        Console.WriteLine($"BackgroundRefresh set to: {externalConnection.BackgroundRefresh}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error setting BackgroundRefresh: {ex.Message}");
                    }

                    // Note: Aspose.Cells does not expose a direct RefreshData method for ExternalConnection.
                    // Setting BackgroundRefresh to false ensures that any subsequent refresh (e.g., when the workbook is opened) occurs synchronously.
                }
            }

            // ------------------------------------------------------------
            // 4. Save the workbook to persist the changes.
            // ------------------------------------------------------------
            const string outputPath = "QueryTableBackgroundRefreshResult.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception saveEx)
            {
                Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
            }
        }
    }
}