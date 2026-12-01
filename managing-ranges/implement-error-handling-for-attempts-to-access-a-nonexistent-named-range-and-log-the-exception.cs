// Title: C# – Catch and log exceptions for missing named ranges using Aspose.Cells
// Common Searches: how to catch Aspose.Cells GetRangeByName exception for a non‑existent named range in C# | log error when retrieving a named range that does not exist with Aspose.Cells | Aspose.Cells workbook named range not found handling and logging example | C# write exception details to error.log after GetRangeByName failure
// Tags: Aspose.Cells GetRangeByName exception handling | named range not found logging C# | InvalidOperationException for missing range Aspose.Cells | error.log file writing in .NET workbook operations | workbook creation and named range management Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, adds data and a named range called "ExistingRange", saves it, and then retrieves that range successfully. It deliberately attempts to retrieve a non‑existent range "NonExistentRange" using Worksheets.GetRangeByName; if the call returns null, an InvalidOperationException is thrown. All operations are wrapped in try‑catch blocks that forward exceptions to a LogException method, which writes the full exception details to the console and appends them to an "error.log" file.
class Program
{
    static void Main()
    {
        Workbook workbook = null;

        // -----------------------------------------------------------------
        // 1. Create a workbook, add data and a named range, then save it
        // -----------------------------------------------------------------
        try
        {
            workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data
            worksheet.Cells["A1"].PutValue("Header");
            worksheet.Cells["A2"].PutValue(123);
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["B2"].PutValue(456);

            // Create a named range called "ExistingRange" covering A1:B2
            Aspose.Cells.Range existingRange = worksheet.Cells.CreateRange("A1", "B2");
            existingRange.Name = "ExistingRange";

            // Save the workbook (optional, just to have a file on disk)
            string workbookPath = "NamedRangeDemo.xlsx";

            // Ensure the directory exists before saving
            string directory = Path.GetDirectoryName(Path.GetFullPath(workbookPath));
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            workbook.Save(workbookPath);
            Console.WriteLine($"Workbook saved to {Path.GetFullPath(workbookPath)}");
        }
        catch (Exception ex)
        {
            LogException(ex);
        }

        // If workbook creation failed, skip further processing
        if (workbook == null)
        {
            Console.WriteLine("Workbook was not created. Exiting.");
            return;
        }

        // -----------------------------------------------------------------
        // 2. Access an existing named range – should succeed
        // -----------------------------------------------------------------
        try
        {
            Aspose.Cells.Range retrieved = workbook.Worksheets.GetRangeByName("ExistingRange");
            Console.WriteLine($"Successfully retrieved named range 'ExistingRange' with address: {retrieved.RefersTo}");
        }
        catch (Exception ex)
        {
            LogException(ex);
        }

        // -----------------------------------------------------------------
        // 3. Attempt to access a non‑existent named range – should throw
        // -----------------------------------------------------------------
        try
        {
            // This name does NOT exist in the workbook
            Aspose.Cells.Range missing = workbook.Worksheets.GetRangeByName("NonExistentRange");

            // Aspose.Cells may return null instead of throwing; treat that as an error
            if (missing == null)
                throw new InvalidOperationException("Named range 'NonExistentRange' was not found.");

            // If no exception, output its address (unlikely)
            Console.WriteLine($"Unexpectedly found range: {missing.RefersTo}");
        }
        catch (Exception ex)
        {
            LogException(ex);
        }
    }

    /// <param name="ex">The exception to log.</param>
    static void LogException(Exception ex)
    {
        string logFilePath = "error.log";
        string timeStamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
        string logEntry = $"[{timeStamp}] {ex.GetType().FullName}: {ex.Message}{Environment.NewLine}{ex.StackTrace}{Environment.NewLine}";

        // Write to console
        Console.WriteLine(logEntry);

        // Append to log file (creates the file if it does not exist)
        try
        {
            File.AppendAllText(logFilePath, logEntry);
            Console.WriteLine($"Exception details written to {Path.GetFullPath(logFilePath)}");
        }
        catch (Exception fileEx)
        {
            // If logging to file fails, output a warning
            Console.WriteLine($"Failed to write to log file: {fileEx.Message}");
        }
    }
}
