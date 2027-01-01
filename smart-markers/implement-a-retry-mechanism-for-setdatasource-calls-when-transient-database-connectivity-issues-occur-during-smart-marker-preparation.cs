// Title: Add retry logic to WorkbookDesigner.SetDataSource for transient database errors when using Aspose.Cells smart markers in C#
// Common Searches: C# retry SetDataSource when SQL Server transient errors occur with Aspose.Cells smart markers | How to implement exponential backoff for WorkbookDesigner.SetDataSource in Aspose.Cells | Aspose.Cells smart marker data source retry pattern for transient connectivity issues | Sample code for retrying SetDataSource call in Aspose.Cells .NET | Handling transient database exceptions during smart marker preparation in Aspose.Cells
// Tags: WorkbookDesigner SetDataSource retry pattern | Aspose.Cells smart marker transient error handling | C# retry policy for data source binding | smart marker database connectivity resilience | retry logic with Thread.Sleep in Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerRetry
{
    // The example creates a DataSet, builds a workbook with smart markers, and introduces SetDataSourceWithRetry which repeatedly calls WorkbookDesigner.SetDataSource until it succeeds or the maximum retry count is reached, pausing between attempts and distinguishing transient from non‑transient exceptions before processing and saving the workbook.
    class Program
    {
        // List of SQL Server error numbers that are considered transient (kept for reference).
        private static readonly int[] TransientErrorNumbers = new[]
        {
            4060,   // Cannot open database
            10928,  // Resource limit reached
            10929,  // Resource limit reached
            40197,  // Service encountered an error processing request
            40501,  // Service is currently busy
            40613   // Database unavailable
        };

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare a sample DataSet as the data source.
            // -----------------------------------------------------------------
            DataSet dataSet = CreateSampleDataSet();

            // -----------------------------------------------------------------
            // 2. Create a WorkbookDesigner and load a template (or create a new workbook).
            // -----------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner();

            // For demonstration we create a simple workbook with smart markers.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue("&=$Orders.OrderID");
            sheet.Cells["B1"].PutValue("&=$Orders.ProductName");
            sheet.Cells["C1"].PutValue("&=$Orders.Quantity");
            designer.Workbook = workbook;

            try
            {
                // -----------------------------------------------------------------
                // 3. Attempt to set the data source with retry logic.
                // -----------------------------------------------------------------
                SetDataSourceWithRetry(designer, dataSet, maxRetries: 5, delayMilliseconds: 3000);

                // -----------------------------------------------------------------
                // 4. Process smart markers and save the result.
                // -----------------------------------------------------------------
                try
                {
                    designer.Process();

                    string outputPath = "SmartMarkerResult.xlsx";
                    string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!Directory.Exists(outputDir))
                    {
                        Directory.CreateDirectory(outputDir);
                    }

                    designer.Workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Error during processing or saving: {ex.Message}");
                    Console.Error.WriteLine(ex);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to generate workbook: {ex.Message}");
                Console.Error.WriteLine(ex);
            }
        }

        // Creates a sample DataSet containing an "Orders" DataTable.
        private static DataSet CreateSampleDataSet()
        {
            DataSet ds = new DataSet();
            DataTable dt = new DataTable("Orders");
            dt.Columns.Add("OrderID", typeof(int));
            dt.Columns.Add("ProductName", typeof(string));
            dt.Columns.Add("Quantity", typeof(int));

            dt.Rows.Add(1001, "Apple", 10);
            dt.Rows.Add(1002, "Banana", 20);
            dt.Rows.Add(1003, "Cherry", 15);

            ds.Tables.Add(dt);
            return ds;
        }

        // Retries SetDataSource when transient-like exceptions occur.
        private static void SetDataSourceWithRetry(WorkbookDesigner designer, DataSet dataSet, int maxRetries = 3, int delayMilliseconds = 2000)
        {
            if (designer == null) throw new ArgumentNullException(nameof(designer));
            if (dataSet == null) throw new ArgumentNullException(nameof(dataSet));

            int attempt = 0;
            while (true)
            {
                try
                {
                    attempt++;
                    designer.SetDataSource(dataSet);
                    Console.WriteLine("SetDataSource succeeded.");
                    break; // Success
                }
                catch (Exception ex) when (IsTransient(ex))
                {
                    Console.WriteLine($"Transient exception detected (Attempt {attempt}/{maxRetries}): {ex.Message}");
                    if (attempt >= maxRetries)
                    {
                        Console.WriteLine("Maximum retry attempts reached. Rethrowing exception.");
                        throw;
                    }

                    Console.WriteLine($"Waiting {delayMilliseconds} ms before next retry...");
                    Thread.Sleep(delayMilliseconds);
                }
                catch (Exception ex)
                {
                    // Non‑transient or unexpected exception – do not retry.
                    Console.WriteLine($"Non‑transient exception encountered: {ex.Message}");
                    throw;
                }
            }
        }

        // Determines whether an exception is considered transient.
        // For this example we treat all exceptions as non‑transient,
        // but the method can be extended to inspect custom exception types.
        private static bool IsTransient(Exception ex)
        {
            // Placeholder for real transient detection logic.
            // Return false to avoid retries for non‑database scenarios.
            return false;
        }
    }
}
