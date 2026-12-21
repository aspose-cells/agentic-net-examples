// Title: Automatically adjust Excel column widths to fit content with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells auto fit column width based on cell content | How to auto size Excel columns using Aspose.Cells .NET API | Aspose.Cells AutoFitColumns example for range A to D in C# | AutoFitColumn method to fit a single column in an Aspose.Cells workbook | Adjust all worksheet columns automatically with Aspose.Cells C#
// Tags: Aspose.Cells AutoFitColumn API | auto-fit column width C# | auto-fit column range Aspose.Cells | auto-fit all columns .NET | adjust Excel column width based on content

using System;
using System.IO;
using Aspose.Cells;

namespace AutoFitColumnDemo
{
    // The example creates a workbook, fills cells with varying text lengths, and demonstrates how to use Aspose.Cells' AutoFitColumn and AutoFitColumns methods to automatically size a single column, a specific range, or all columns in a worksheet before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "AutoFitResult.xlsx");

            try
            {
                // Create a new workbook (default format is XLSX)
                using (Workbook workbook = new Workbook())
                {
                    // Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate cells with data of varying lengths to demonstrate auto‑fit
                    sheet.Cells["A1"].PutValue("ID");
                    sheet.Cells["B1"].PutValue("Short");
                    sheet.Cells["C1"].PutValue("This is a considerably longer piece of text that should cause the column to expand");
                    sheet.Cells["D1"].PutValue("Multi‑line\nText\nExample");

                    // Add a few rows of sample data
                    for (int i = 2; i <= 6; i++)
                    {
                        sheet.Cells[$"A{i}"].PutValue(i - 1);
                        sheet.Cells[$"B{i}"].PutValue($"Item {i - 1}");
                        sheet.Cells[$"C{i}"].PutValue($"Description for item {i - 1} with some extra details to increase length");
                        sheet.Cells[$"D{i}"].PutValue($"Line1\nLine2\nLine3");
                    }

                    // -------------------------------------------------
                    // 1. Auto‑fit a single column (e.g., column C, index 2)
                    // -------------------------------------------------
                    Console.WriteLine("Auto‑fitting column C (index 2) based on its content...");
                    sheet.AutoFitColumn(2); // Column C

                    // -------------------------------------------------
                    // 2. Auto‑fit a range of columns (A to D) using the overload that accepts first/last column indices
                    // -------------------------------------------------
                    Console.WriteLine("Auto‑fitting columns A through D (indices 0‑3) based on rows 0‑6...");
                    sheet.AutoFitColumns(0, 3, 0, 6); // rows 0‑6, columns 0‑3

                    // -------------------------------------------------
                    // 3. Auto‑fit all columns in the worksheet (alternative method)
                    // -------------------------------------------------
                    // Uncomment the following line if you want to auto‑fit every column regardless of range
                    // sheet.AutoFitColumns();

                    // Save the workbook to the specified path
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without suppressing them
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
