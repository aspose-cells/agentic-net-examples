// Title: Ensuring Aspose.Cells Workbook is disposed in a finally block with C# try‑catch‑finally
// Common Searches: C# try-catch-finally pattern for disposing Aspose.Cells Workbook objects | how to release Aspose.Cells workbook resources on exception in .NET | Aspose.Cells workbook.Dispose inside finally block example | prevent memory leaks when using Aspose.Cells Workbook in C# | safe cleanup of Aspose.Cells Excel workbook after processing
// Tags: Aspose.Cells workbook disposal in finally | C# try-catch-finally Aspose.Cells resource cleanup | exception‑safe Excel workbook handling with Aspose.Cells | Aspose.Cells memory leak prevention .NET | dispose Aspose.Cells Workbook after save

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookDisposalDemo
{
    // Demonstrates loading, modifying, and saving an Excel file with Aspose.Cells in C#, and uses a try‑catch‑finally structure to guarantee that the Workbook object is disposed, ensuring resources are released even when exceptions occur.
    class Program
    {
        static int Main(string[] args)
        {
            // Define input and output file paths (relative to the executable directory)
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            // Ensure there is an input file; if not, create a simple workbook to work with
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found. Creating a sample workbook at '{inputPath}'.");
                Workbook sample = new Workbook();
                Worksheet sheet = sample.Worksheets[0];
                sheet.Name = "SampleSheet";
                sheet.Cells["A1"].PutValue("Original Value");
                sample.Save(inputPath, SaveFormat.Xlsx);
                sample.Dispose();
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook from the input file
                Console.WriteLine($"Loading workbook from '{inputPath}'.");
                workbook = new Workbook(inputPath);

                // Perform some operations – for example, modify a cell value
                Worksheet ws = workbook.Worksheets[0];
                Console.WriteLine($"Original value in A1: {ws.Cells["A1"].StringValue}");
                ws.Cells["A1"].PutValue("Updated Value");
                Console.WriteLine($"Updated value in A1: {ws.Cells["A1"].StringValue}");

                // Save the modified workbook to the output path
                Console.WriteLine($"Saving modified workbook to '{outputPath}'.");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully.");
            }
            catch (Exception ex)
            {
                // Log the exception details – do not hide failures
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1; // Non‑zero exit code indicates failure
            }
            finally
            {
                // Guarantee that the workbook is disposed even if an exception occurs
                if (workbook != null)
                {
                    try
                    {
                        workbook.Dispose();
                        Console.WriteLine("Workbook resources have been released.");
                    }
                    catch (Exception disposeEx)
                    {
                        // Log any disposal errors but do not rethrow to avoid masking the original exception
                        Console.Error.WriteLine("Error during workbook disposal:");
                        Console.Error.WriteLine(disposeEx.Message);
                    }
                }
            }

            return 0; // Success
        }
    }
}
