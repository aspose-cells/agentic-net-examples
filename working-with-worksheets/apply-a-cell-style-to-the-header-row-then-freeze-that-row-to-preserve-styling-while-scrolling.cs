using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsHeaderFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            // If you have an existing workbook to style, set inputPath to that file.
            // For this demo we will create a new workbook, so inputPath is optional.
            string inputPath = "HeaderData.xlsx";   // Change if you have a source file
            string outputPath = "HeaderData_Frozen.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists, otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // Access the first worksheet (index 0)
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Populate some sample data (header + rows)
                // -------------------------------------------------
                // Header row (row 0)
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Department");
                sheet.Cells["D1"].PutValue("Salary");

                // Sample data rows
                sheet.Cells["A2"].PutValue(101);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue("Finance");
                sheet.Cells["D2"].PutValue(75000);

                sheet.Cells["A3"].PutValue(102);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue("HR");
                sheet.Cells["D3"].PutValue(68000);

                sheet.Cells["A4"].PutValue(103);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue("IT");
                sheet.Cells["D4"].PutValue(82000);

                // -------------------------------------------------
                // 2. Create a style for the header row
                // -------------------------------------------------
                Style headerStyle = workbook.CreateStyle();

                // Font: bold, white color
                headerStyle.Font.IsBold = true;
                headerStyle.Font.Color = Color.White;

                // Fill: solid background, dark blue
                headerStyle.ForegroundColor = Color.FromArgb(0, 70, 127);
                headerStyle.Pattern = BackgroundType.Solid;

                // Alignment: center both horizontally and vertically
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;
                headerStyle.VerticalAlignment = TextAlignmentType.Center;

                // Apply the style to the header range (A1:D1)
                StyleFlag styleFlag = new StyleFlag { All = true };
                AsposeRange headerRange = sheet.Cells.CreateRange("A1:D1");
                headerRange.ApplyStyle(headerStyle, styleFlag);

                // Adjust row height to better display the header
                sheet.Cells.SetRowHeight(0, 20);

                // -------------------------------------------------
                // 3. Freeze the header row
                // -------------------------------------------------
                // FreezePanes(row, column, freezedRows, freezedColumns)
                // To freeze the top row, we split at the first row (index 1) and keep 1 row visible.
                sheet.FreezePanes(1, 0, 1, 0);
                Console.WriteLine("Header row styled and frozen successfully.");

                // -------------------------------------------------
                // 4. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors without swallowing them
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}