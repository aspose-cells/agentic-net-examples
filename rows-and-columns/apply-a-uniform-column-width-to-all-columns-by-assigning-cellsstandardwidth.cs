// Title: Apply a uniform column width to every column in an Aspose.Cells worksheet using Cells.StandardWidth (C#)
// Common Searches: how to set the same column width for all columns in an Aspose.Cells workbook using C# | Aspose.Cells C# set default column width for entire worksheet | apply uniform column width to existing columns with Cells.StandardWidth | C# code to set column width for all columns in an XLSX file using Aspose.Cells | set column width programmatically for every column in Aspose.Cells .NET
// Tags: Cells.StandardWidth usage in .NET | worksheet column width baseline Aspose.Cells | programmatic column width setting C# | set column width for existing columns Aspose.Cells | Aspose.Cells column width configuration

using System;
using System.IO;
using Aspose.Cells;

namespace UniformColumnWidthDemo
{
    // Demonstrates creating a workbook, populating it with sample data, setting Cells.StandardWidth to define a uniform column width, explicitly applying that width to all existing columns, and saving the result as an XLSX file using Aspose.Cells for .NET.
    class Program
    {
        static void Main()
        {
            try
            {
                // ------------------------------------------------------------
                // Apply license if you have one. If not, the library works in
                // evaluation mode (a watermark will be added to the output).
                // ------------------------------------------------------------
                const string licensePath = "Aspose.Total.lic";
                if (File.Exists(licensePath))
                {
                    var license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                else
                {
                    Console.WriteLine("License file not found. Running in evaluation mode.");
                }

                // ------------------------------------------------------------
                // Create a new workbook and fill it with some sample data.
                // ------------------------------------------------------------
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                worksheet.Name = "DemoSheet";

                // Header row
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Quantity");
                worksheet.Cells["C1"].PutValue("Price");

                // Sample rows
                for (int i = 2; i <= 10; i++)
                {
                    worksheet.Cells[$"A{i}"].PutValue($"Item {i - 1}");
                    worksheet.Cells[$"B{i}"].PutValue(i * 10);
                    worksheet.Cells[$"C{i}"].PutValue(i * 1.5);
                }

                // ------------------------------------------------------------
                // Apply a uniform column width to all columns.
                // ------------------------------------------------------------
                // Set the default column width for the worksheet (in characters).
                // This affects all columns that have not been explicitly sized.
                worksheet.Cells.StandardWidth = 20;
                Console.WriteLine($"Uniform column width applied: StandardWidth = {worksheet.Cells.StandardWidth} characters.");

                // Ensure any previously auto‑sized columns also adopt the width.
                int maxColumn = worksheet.Cells.MaxColumn;
                for (int col = 0; col <= maxColumn; col++)
                {
                    worksheet.Cells.SetColumnWidth(col, worksheet.Cells.StandardWidth);
                }
                Console.WriteLine("Column widths set for all existing columns.");

                // ------------------------------------------------------------
                // Save the workbook.
                // ------------------------------------------------------------
                const string outputFile = "UniformColumnWidth.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
