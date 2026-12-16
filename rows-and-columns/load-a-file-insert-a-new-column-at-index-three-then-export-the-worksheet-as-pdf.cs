// Title: C# example: Insert a column at index 3 in an Excel worksheet and export the sheet to PDF using Aspose.Cells
// Common Searches: C# Aspose.Cells insert column at specific index and save worksheet as PDF | How to add a new column to an Excel file and convert it to PDF with Aspose.Cells .NET | Aspose.Cells .NET insert column before exporting workbook to PDF | Insert column at zero‑based index 3 using Aspose.Cells and generate PDF output | Command‑line tool for inserting a column in Excel and creating a PDF with Aspose.Cells C#
// Tags: Aspose.Cells InsertColumn API | Excel column insertion C# | Workbook to PDF conversion Aspose.Cells | SaveFormat.Pdf Aspose.Cells example | AutoFitColumn after column insertion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfExport
{
    // This C# console program loads an Excel workbook, inserts a new column at zero‑based index 3 in the first worksheet, auto‑fits the column, and saves the modified worksheet as a PDF using Aspose.Cells, handling command‑line arguments and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfExport <input_excel_path> <output_pdf_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded successfully from \"{inputPath}\".");

                // Access the first worksheet (you can change the index or name as needed).
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet \"{worksheet.Name}\" (Index: {worksheet.Index}).");

                // Insert a new column at index 3 (zero‑based, i.e., the fourth column in Excel terms).
                // The Cells collection provides the InsertColumn method.
                worksheet.Cells.InsertColumn(3);
                Console.WriteLine("Inserted a new column at index 3.");

                // Optional: Auto‑fit the newly inserted column to make the output look tidy.
                worksheet.AutoFitColumn(3);

                // Save the modified worksheet as a PDF.
                // Using the standard Save method with SaveFormat.Pdf.
                workbook.Save(outputPath, SaveFormat.Pdf);
                Console.WriteLine($"Worksheet exported to PDF successfully: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Catch any exception and display a meaningful message.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
