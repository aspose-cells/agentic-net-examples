using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsFreezeDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Demonstrates creating (or loading) a workbook, freezing panes,
        /// and guaranteeing disposal of the Workbook object via a using statement.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments:
        /// args[0] – path to an existing Excel file to load (if omitted a new workbook is created).
        /// args[1] – path where the resulting workbook will be saved (if omitted "FrozenDemo.xlsx" is used).
        /// </param>
        static void Main(string[] args)
        {
            string inputPath = args.Length > 0 ? args[0] : string.Empty;
            string outputPath = args.Length > 1 ? args[1] : "FrozenDemo.xlsx";

            try
            {
                // Ensure the Workbook is disposed properly.
                using (Workbook workbook = CreateOrLoadWorkbook(inputPath))
                {
                    // Access the first worksheet.
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate sample data.
                    PopulateSampleData(sheet);

                    // Freeze panes at cell C3 (rows 0‑2 and columns 0‑2 stay visible).
                    sheet.FreezePanes("C3", 2, 2);

                    // Set a zoom level for easier viewing.
                    sheet.Zoom = 120; // 120%

                    // Save the workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Workbook processed successfully. Saved to \"{Path.GetFullPath(outputPath)}\".");
                } // Workbook.Dispose() is called automatically here.
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them.
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a new Workbook instance or loads an existing file if a valid path is supplied.
        /// </summary>
        /// <param name="path">Full path to an existing Excel file, or empty/null to create a new workbook.</param>
        /// <returns>An initialized Workbook object.</returns>
        private static Workbook CreateOrLoadWorkbook(string path)
        {
            if (!string.IsNullOrWhiteSpace(path) && File.Exists(path))
            {
                // Load the workbook from the provided file.
                return new Workbook(path);
            }

            // No valid input file – create a fresh workbook with the default format (XLSX).
            return new Workbook();
        }

        /// <summary>
        /// Inserts sample data into the worksheet to illustrate the freeze effect.
        /// </summary>
        /// <param name="sheet">The worksheet to populate.</param>
        private static void PopulateSampleData(Worksheet sheet)
        {
            // Header row
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["C1"].PutValue("Quantity");
            sheet.Cells["D1"].PutValue("Price");

            // Sample rows
            for (int i = 2; i <= 20; i++)
            {
                sheet.Cells[$"A{i}"].PutValue(i - 1);
                sheet.Cells[$"B{i}"].PutValue($"Item {i - 1}");
                sheet.Cells[$"C{i}"].PutValue((i - 1) * 10);
                sheet.Cells[$"D{i}"].PutValue(((i - 1) * 1.5).ToString("F2"));
            }

            // Create a simple table (ListObject) for readability (optional).
            int tableIndex = sheet.ListObjects.Add("A1", "D20", true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.TableStyleType = TableStyleType.TableStyleMedium2;
        }
    }
}