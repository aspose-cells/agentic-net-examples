// Title: How to set a built‑in workbook theme and apply it to all existing cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set workbook theme to Good style and apply to all cells | apply built‑in style to every populated cell in an Excel workbook with Aspose.Cells | C# code to change workbook theme and refresh cell formatting using Aspose.Cells | iterate through worksheets and set style programmatically with Aspose.Cells .NET | save workbook after applying built‑in theme with Aspose.Cells C#
// Tags: Aspose.Cells workbook theme assignment | CreateBuiltinStyle Good example | bulk cell style update Aspose.Cells | worksheet cell iteration SetStyle | export workbook to Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace SetWorkbookThemeDemo
{
    // The sample loads an existing Excel file or creates a new workbook, displays its current theme, creates the built‑in "Good" style via CreateBuiltinStyle, loops through each worksheet and every populated cell to apply the style with SetStyle, then saves the workbook as an Xlsx file and disposes the Workbook object.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (if you have one). If the file does not exist,
            // a new workbook with sample data will be created.
            string sourcePath = "SourceWorkbook.xlsx";
            Workbook workbook = null;

            try
            {
                if (File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Populate some sample data
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(120);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(85);
                }

                // ------------------------------------------------------------
                // 1. Display the current workbook theme (read‑only property).
                // ------------------------------------------------------------
                Console.WriteLine($"Current workbook theme: \"{workbook.Theme}\".");

                // ------------------------------------------------------------
                // 2. Choose a built‑in style to apply to all cells.
                // ------------------------------------------------------------
                // Built‑in styles are defined by the BuiltinStyleType enumeration.
                // For this demo we use the "Good" style, which applies a light green fill
                // and a dark green font – a typical conditional formatting style.
                Style builtinStyle = workbook.CreateBuiltinStyle(BuiltinStyleType.Good);
                Console.WriteLine("Created built‑in style: Good.");

                // ------------------------------------------------------------
                // 3. Apply the built‑in style to every cell that already has a value.
                // ------------------------------------------------------------
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Skip cells that have never been accessed (null value).
                            if (cell.Type != CellValueType.IsNull)
                            {
                                // Apply the built‑in style directly.
                                cell.SetStyle(builtinStyle);
                            }
                        }
                    }
                }

                Console.WriteLine("All existing cells have been updated with the built‑in style.");

                // ------------------------------------------------------------
                // 4. Save the modified workbook.
                // ------------------------------------------------------------
                string outputPath = "WorkbookWithThemeAndStyle.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Dispose the workbook if it implements IDisposable.
                workbook?.Dispose();
            }
        }
    }
}
