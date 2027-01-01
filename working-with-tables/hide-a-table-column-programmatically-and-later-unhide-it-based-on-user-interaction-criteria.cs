// Title: Programmatically hide a column in an Excel workbook and later unhide it with Aspose.Cells for .NET
// Common Searches: Aspose.Cells hide column in Excel workbook C# example | C# unhide column and set width using Aspose.Cells | Toggle column visibility based on user input with Aspose.Cells .NET | Save Excel file after hiding a column using Aspose.Cells | Prompt user to unhide hidden column in Aspose.Cells C#
// Tags: Aspose.Cells hidecolumn API | Aspose.Cells unhidecolumn with custom width | Excel column visibility management C# | Worksheet cells hide column method | Worksheet cells unhide column method

using System;
using System.IO;
using Aspose.Cells;

namespace HideUnhideColumnDemo
{
    // The sample loads an existing workbook or creates a new one, hides column B (index 1) using Worksheet.Cells.HideColumn, saves the workbook, then asks the user whether to unhide the column. If confirmed, it unhides the column with a specified width via Worksheet.Cells.UnhideColumn and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths
            string sourceFile = "SampleWorkbook.xlsx";
            string hiddenFile = "WorkbookColumnHidden.xlsx";
            string unhiddenFile = "WorkbookColumnUnhidden.xlsx";

            try
            {
                // Ensure the source workbook exists; if not, create a simple workbook with sample data
                Workbook workbook;
                if (File.Exists(sourceFile))
                {
                    workbook = new Workbook(sourceFile);
                    Console.WriteLine($"Loaded existing workbook: {sourceFile}");
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Populate some sample data in columns A to D
                    ws.Cells["A1"].PutValue("Header A");
                    ws.Cells["B1"].PutValue("Header B");
                    ws.Cells["C1"].PutValue("Header C");
                    ws.Cells["D1"].PutValue("Header D");

                    for (int i = 2; i <= 10; i++)
                    {
                        ws.Cells[$"A{i}"].PutValue($"A{i - 1}");
                        ws.Cells[$"B{i}"].PutValue($"B{i - 1}");
                        ws.Cells[$"C{i}"].PutValue($"C{i - 1}");
                        ws.Cells[$"D{i}"].PutValue($"D{i - 1}");
                    }

                    workbook.Save(sourceFile);
                    Console.WriteLine($"Created sample workbook: {sourceFile}");
                }

                // Hide column B (index 1)
                Worksheet worksheet = workbook.Worksheets[0];
                int columnToHide = 1; // Column B (0‑based index)

                // Hide the column
                worksheet.Cells.HideColumn(columnToHide);
                Console.WriteLine($"Column B (index {columnToHide}) has been hidden.");

                // Save the workbook with the hidden column
                workbook.Save(hiddenFile);
                Console.WriteLine($"Workbook saved with hidden column: {hiddenFile}");

                // Prompt user for unhide action
                Console.WriteLine("Do you want to unhide column B? (y/n)");
                string response = Console.ReadLine()?.Trim().ToLowerInvariant();

                if (response == "y" || response == "yes")
                {
                    // Unhide the column. Provide a width (e.g., 12 points)
                    double columnWidth = 12.0;
                    worksheet.Cells.UnhideColumn(columnToHide, columnWidth);
                    Console.WriteLine($"Column B (index {columnToHide}) has been unhidden with width {columnWidth}.");

                    // Save the workbook with the column unhidden
                    workbook.Save(unhiddenFile);
                    Console.WriteLine($"Workbook saved with column unhidden: {unhiddenFile}");
                }
                else
                {
                    Console.WriteLine("Column remains hidden. No further action taken.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }

            Console.WriteLine("Press any key to exit.");
            Console.ReadKey();
        }
    }
}
