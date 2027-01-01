using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace WorksheetTabColorAndFreeze
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to an existing Excel file to modify.
        /// If omitted, a new workbook will be created in memory.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine whether we work with an existing file or a fresh workbook.
                Workbook workbook;
                string sourcePath = null;

                if (args.Length > 0 && File.Exists(args[0]))
                {
                    sourcePath = Path.GetFullPath(args[0]);
                    Console.WriteLine($"Loading workbook from \"{sourcePath}\"...");
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied – creating a new workbook.");
                    workbook = new Workbook(); // default Xlsx format

                    // Populate a few cells so the result is visible.
                    Worksheet wsNew = workbook.Worksheets[0];
                    wsNew.Name = "DemoSheet";
                    wsNew.Cells["A1"].PutValue("Item");
                    wsNew.Cells["B1"].PutValue("Price");
                    wsNew.Cells["A2"].PutValue("Apple");
                    wsNew.Cells["B2"].PutValue(2.5);
                    wsNew.Cells["A3"].PutValue("Orange");
                    wsNew.Cells["B3"].PutValue(1.8);
                }

                // Access the first worksheet (or the one we just created).
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet \"{worksheet.Name}\".");

                // -----------------------------------------------------------------
                // 1. Change the worksheet tab color.
                // -----------------------------------------------------------------
                // Any System.Drawing.Color can be used. Here we pick a bright orange.
                Color tabColor = Color.Orange;
                worksheet.TabColor = tabColor;
                Console.WriteLine($"Tab color set to {tabColor}.");

                // -----------------------------------------------------------------
                // 2. Freeze the first column so it stays visible when scrolling.
                // -----------------------------------------------------------------
                // FreezePanes(string cellName, int freezedRows, int freezedColumns) freezes rows above
                // 'freezedRows' and columns left of 'freezedColumns' at the specified cell.
                // To freeze only column A, split at cell B1 and freeze 0 rows, 1 column.
                worksheet.FreezePanes("B1", 0, 1);
                Console.WriteLine("First column frozen (column A).");

                // -----------------------------------------------------------------
                // 3. Save the modified workbook.
                // -----------------------------------------------------------------
                string outputPath;
                if (!string.IsNullOrEmpty(sourcePath))
                {
                    // Save alongside the source file with a suffix.
                    string dir = Path.GetDirectoryName(sourcePath);
                    string nameWithoutExt = Path.GetFileNameWithoutExtension(sourcePath);
                    outputPath = Path.Combine(dir, $"{nameWithoutExt}_TabColor_Frozen.xlsx");
                }
                else
                {
                    // Save to the current directory.
                    outputPath = Path.Combine(Directory.GetCurrentDirectory(), "TabColor_Frozen.xlsx");
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception is reported to the console.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}