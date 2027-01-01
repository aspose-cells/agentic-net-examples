// Title: How to import a mixed‑type ArrayList into an Excel worksheet and format the date column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# import ArrayList with strings integers dates booleans into worksheet | Set custom date format for a column after ImportArrayList in Aspose.Cells .NET | Specify column data types when using Worksheet.Cells.ImportArrayList in C# | Apply mm-dd-yyyy style to a specific column in an Aspose.Cells workbook | Save imported ArrayList data as .xlsx using Aspose.Cells for .NET
// Tags: ImportArrayList mixed types C# Aspose.Cells | date column styling Aspose.Cells | column type mapping Aspose.Cells | export workbook to xlsx Aspose.Cells | ArrayList worksheet population Aspose.Cells

using System;
using System.Collections;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsArrayListImportDemo
{
    // The example creates a new workbook, builds an ArrayList containing a header row and data rows with string, integer, DateTime, and boolean values, imports the list into the first worksheet starting at A1 using Worksheet.Cells.ImportArrayList, defines a custom "mm-dd-yyyy" style and applies it to every cell in the BirthDate column, and finally saves the workbook as "ArrayListImportDemo.xlsx".
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Prepare mixed‑type data in an ArrayList.
                // Each entry in the ArrayList represents a row.
                // ------------------------------------------------------------
                ArrayList data = new ArrayList();

                // Header row (field names)
                data.Add(new object[] { "Name", "Age", "BirthDate", "IsMember" });

                // Data rows
                data.Add(new object[] { "Alice", 28, new DateTime(1995, 5, 12), true });
                data.Add(new object[] { "Bob", 35, new DateTime(1988, 11, 23), false });
                data.Add(new object[] { "Charlie", 22, new DateTime(2000, 2, 5), true });
                data.Add(new object[] { "Diana", 30, new DateTime(1992, 8, 30), false });

                // ------------------------------------------------------------
                // 2. Import the ArrayList into the worksheet.
                // The data will start at cell A1 (row 0, column 0).
                // ------------------------------------------------------------
                worksheet.Cells.ImportArrayList(data, 0, 0, true);
                Console.WriteLine("Data imported successfully.");

                // ------------------------------------------------------------
                // 3. Apply a date format to the BirthDate column (index 2).
                // ------------------------------------------------------------
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "mm-dd-yyyy";

                // Apply the style to each cell in the column (including header).
                int lastRow = worksheet.Cells.MaxDataRow;
                for (int row = 0; row <= lastRow; row++)
                {
                    worksheet.Cells[row, 2].SetStyle(dateStyle);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                string outputPath = "ArrayListImportDemo.xlsx";

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
