// Title: How to open a local XLSX file with the Aspose.Cells Workbook constructor in C# and save a copy
// Common Searches: C# Aspose.Cells open Excel file from local path using Workbook constructor | load an .xlsx workbook with Aspose.Cells and check if file exists in .NET | Aspose.Cells example to read worksheet count after opening workbook | save a copy of an opened workbook with Aspose.Cells C# | command line argument for Excel file path Aspose.Cells .NET example
// Tags: Aspose.Cells workbook constructor file path usage | validate Excel file existence before Aspose.Cells load | retrieve number of worksheets via Aspose.Cells API | export opened workbook to new XLSX with Aspose.Cells | C# .NET Aspose.Cells open and save workbook workflow

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsOpenExample
{
    // The sample determines the Excel file path (from a command‑line argument or a default), verifies the file exists, opens the XLSX workbook using the Aspose.Cells Workbook constructor, prints the file name, worksheet count and first sheet name, and finally saves a copy of the workbook as opened_copy.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the file path (command‑line argument or default).
            string filePath = args.Length > 0 ? args[0] : "sample.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            Workbook workbook = null;

            // Load the workbook using the constructor that accepts a file path.
            try
            {
                workbook = new Workbook(filePath);
                Console.WriteLine("Workbook opened successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open workbook: {ex.Message}");
                return;
            }

            // Display basic information about the loaded workbook.
            try
            {
                Console.WriteLine($"File Name: {Path.GetFileName(filePath)}");
                Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");
                if (workbook.Worksheets.Count > 0)
                {
                    Console.WriteLine($"First worksheet name: {workbook.Worksheets[0].Name}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error accessing workbook data: {ex.Message}");
            }

            // Save a copy of the workbook to verify functionality.
            string outputPath = "opened_copy.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
