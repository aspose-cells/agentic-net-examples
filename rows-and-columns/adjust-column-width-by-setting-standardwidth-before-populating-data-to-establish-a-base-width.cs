// Title: Define a base column width using Cells.StandardWidth before populating worksheet data with Aspose.Cells for .NET
// Common Searches: how to define default column width in Aspose.Cells C# before writing data | set Cells.StandardWidth to 20 characters in Aspose.Cells .NET example | Aspose.Cells C# set base column width then adjust a specific column width in pixels | initialize column width for all columns in a new workbook using Aspose.Cells | C# Aspose.Cells set standard column width prior to populating cells
// Tags: Cells.StandardWidth property | default column width Aspose.Cells | initialize worksheet column width C# | SetColumnWidthPixel usage Aspose.Cells | Aspose.Cells column width configuration

using System;
using Aspose.Cells;

namespace AdjustColumnWidthExample
{
    // The example creates a new workbook, sets Cells.StandardWidth to 20 characters as a base width before any data is written, fills sample product rows, optionally widens the first column to 150 pixels with SetColumnWidthPixel, and saves the file as AdjustedColumnWidth.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Obtain the Cells collection which represents the worksheet's cells
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // Set a base column width before any data is written.
                // StandardWidth is expressed in the number of characters of the default font.
                // This width will be applied to all columns that do not have an explicit width set.
                // ------------------------------------------------------------
                cells.StandardWidth = 20; // 20 characters wide

                // Populate some sample data
                cells[0, 0].PutValue("Product");
                cells[0, 1].PutValue("Quantity");
                cells[0, 2].PutValue("Price");

                cells[1, 0].PutValue("Apple");
                cells[1, 1].PutValue(50);
                cells[1, 2].PutValue(0.75);

                cells[2, 0].PutValue("Banana");
                cells[2, 1].PutValue(30);
                cells[2, 2].PutValue(0.55);

                cells[3, 0].PutValue("Cherry");
                cells[3, 1].PutValue(20);
                cells[3, 2].PutValue(1.20);

                // Optionally, adjust a specific column width after data entry
                // For example, make the first column a little wider:
                cells.SetColumnWidthPixel(0, 150); // column index 0, width 150 pixels

                // Save the workbook to disk
                string outputPath = "AdjustedColumnWidth.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("StandardWidth was set to 20 characters before data population.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
