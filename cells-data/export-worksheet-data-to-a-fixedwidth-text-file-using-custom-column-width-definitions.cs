// Title: Export an Excel worksheet to a fixed‑width UTF‑8 text file with custom column widths using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export worksheet to fixed width txt with specific column sizes | set FixedWidthColumnWidths in TxtSaveOptions for .NET | export Excel data as fixed‑width columns preserving headers using Aspose.Cells | C# generate fixed‑width text file from workbook with custom column widths | disable hidden rows and columns when saving Excel as fixed width text with Aspose.Cells | sample code for TxtSaveOptions FixedWidthColumnWidths property in Aspose.Cells
// Tags: Aspose.Cells fixed-width text export | TxtSaveOptions column width definition | export worksheet as fixed-width txt C# | hide rows and columns during Aspose.Cells export | UTF-8 fixed-width file generation Aspose.Cells | custom column widths Excel to txt Aspose

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace FixedWidthExportDemo
{
    // The example creates a workbook, fills it with sample data, defines an int[] of column widths (5, 12, 40), configures TxtSaveOptions via reflection to set FixedWidthColumnWidths, ExportColumnHeaders, and hidden‑row/column flags, then saves the first worksheet as a UTF‑8 fixed‑width text file (FixedWidthExport.txt) and prints a preview of the generated content.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells[0, 0].PutValue("ID");
                cells[0, 1].PutValue("Name");
                cells[0, 2].PutValue("Description");

                // Sample data rows
                for (int i = 1; i <= 5; i++)
                {
                    cells[i, 0].PutValue(i);                                 // ID
                    cells[i, 1].PutValue($"Item_{i:D2}");                    // Name
                    cells[i, 2].PutValue($"This is a longer description for item {i}."); // Description
                }

                // -----------------------------------------------------------------
                // 2. Define custom fixed‑width column sizes (in characters).
                //    The array length must match the number of columns you want to export.
                // -----------------------------------------------------------------
                int[] columnWidths = new int[] { 5, 12, 40 }; // ID:5, Name:12, Description:40

                // -----------------------------------------------------------------
                // 3. Configure TxtSaveOptions for fixed‑width export.
                // -----------------------------------------------------------------
                TxtSaveOptions txtOptions = new TxtSaveOptions(); // parameterless constructor works across versions
                txtOptions.Encoding = Encoding.UTF8;

                // The following properties are available in newer versions.
                // Guard them with reflection to keep compatibility with older releases.
                var txtOptionsType = txtOptions.GetType();

                var fixedWidthProp = txtOptionsType.GetProperty("FixedWidthColumnWidths");
                if (fixedWidthProp != null && fixedWidthProp.CanWrite)
                {
                    fixedWidthProp.SetValue(txtOptions, columnWidths);
                }

                var exportHeadersProp = txtOptionsType.GetProperty("ExportColumnHeaders");
                if (exportHeadersProp != null && exportHeadersProp.CanWrite)
                {
                    exportHeadersProp.SetValue(txtOptions, true);
                }

                var exportHiddenWorksheetProp = txtOptionsType.GetProperty("ExportHiddenWorksheet");
                if (exportHiddenWorksheetProp != null && exportHiddenWorksheetProp.CanWrite)
                {
                    exportHiddenWorksheetProp.SetValue(txtOptions, false);
                }

                var exportHiddenColumnsProp = txtOptionsType.GetProperty("ExportHiddenColumns");
                if (exportHiddenColumnsProp != null && exportHiddenColumnsProp.CanWrite)
                {
                    exportHiddenColumnsProp.SetValue(txtOptions, false);
                }

                var exportHiddenRowsProp = txtOptionsType.GetProperty("ExportHiddenRows");
                if (exportHiddenRowsProp != null && exportHiddenRowsProp.CanWrite)
                {
                    exportHiddenRowsProp.SetValue(txtOptions, false);
                }

                var exportAllSheetsProp = txtOptionsType.GetProperty("ExportAllSheets");
                if (exportAllSheetsProp != null && exportAllSheetsProp.CanWrite)
                {
                    exportAllSheetsProp.SetValue(txtOptions, false);
                }

                // -----------------------------------------------------------------
                // 4. Save the worksheet as a fixed‑width text file.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "FixedWidthExport.txt");

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, txtOptions);

                Console.WriteLine($"Worksheet exported successfully to: {outputPath}");
                Console.WriteLine("Column width definitions used (characters): " + string.Join(", ", columnWidths));

                // -----------------------------------------------------------------
                // 5. (Optional) Display the generated file content on console.
                // -----------------------------------------------------------------
                Console.WriteLine("\n--- File Content Preview ---");
                if (File.Exists(outputPath))
                {
                    foreach (string line in File.ReadAllLines(outputPath))
                    {
                        Console.WriteLine(line);
                    }
                }
                else
                {
                    Console.WriteLine("Exported file not found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
