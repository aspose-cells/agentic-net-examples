// Title: How to catch and log a NullReferenceException when accessing a missing named range with Aspose.Cells in C#
// Common Searches: Aspose.Cells GetRangeByName returns null how to handle exception in C# | C# log error to file when a named range does not exist in an Aspose.Cells workbook | prevent NullReferenceException when accessing a non‑existent named range using Aspose.Cells | example of exception handling for missing named range with Aspose.Cells API | write exception details to a log file for workbook range errors in .NET
// Tags: Aspose.Cells GetRangeByName null handling | C# workbook exception logging Aspose.Cells | named range missing error handling Aspose.Cells | log exception to file .NET Aspose.Cells | null reference protection for named ranges

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace NamedRangeErrorHandlingDemo
{
    // The sample creates a workbook, defines a valid named range, then deliberately calls GetRangeByName with a name that does not exist. Because the method returns null, accessing the range triggers a NullReferenceException. The catch block captures the exception, formats a timestamped message, writes it to the console, and appends it to an error.log file, with a secondary catch to report any I/O failures during logging.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the output workbook and log file
            string workbookPath = "NamedRangeDemo.xlsx";
            string logPath = "error.log";

            // Clear any previous log
            if (File.Exists(logPath))
                File.Delete(logPath);

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                // 3. Define a valid named range called "ExistingRange"
                AsposeRange existingRange = sheet.Cells.CreateRange("A1:B3");
                existingRange.Name = "ExistingRange";

                // Save the workbook (optional, just to have a file on disk)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{workbookPath}'.");
                Console.WriteLine("Defined named range: ExistingRange -> " + existingRange.RefersTo);

                // 4. Attempt to access a non‑existent named range
                Console.WriteLine("\nAttempting to access a non‑existent named range 'MissingRange'...");

                // This call returns null if the name does not exist.
                AsposeRange missingRange = workbook.Worksheets.GetRangeByName("MissingRange");

                // The following line will throw a NullReferenceException because missingRange is null.
                Console.WriteLine("First row of MissingRange: " + missingRange.FirstRow);
            }
            catch (Exception ex)
            {
                // Log the exception details to both console and a log file
                string message = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] Exception while accessing named range: {ex.GetType().Name} - {ex.Message}";
                Console.WriteLine(message);

                try
                {
                    File.AppendAllText(logPath, message + Environment.NewLine);
                    Console.WriteLine($"Exception details written to log file '{logPath}'.");
                }
                catch (IOException ioEx)
                {
                    // If logging to file fails, write the secondary error to console
                    Console.WriteLine($"Failed to write to log file: {ioEx.Message}");
                }
            }
        }
    }
}
