using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables; // For ListObject

namespace SetTableBorderColor
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for input and output workbooks
                string inputPath = "input.xlsx";
                string outputPath = "output.xlsx";

                Workbook workbook;

                // Load existing workbook or create a sample one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();

                    // First worksheet with a sample table
                    Worksheet ws1 = workbook.Worksheets[0];
                    ws1.Name = "SalesData";

                    ws1.Cells["A1"].PutValue("Product");
                    ws1.Cells["B1"].PutValue("Region");
                    ws1.Cells["C1"].PutValue("Units");
                    ws1.Cells["A2"].PutValue("Apple");
                    ws1.Cells["B2"].PutValue("North");
                    ws1.Cells["C2"].PutValue(120);
                    ws1.Cells["A3"].PutValue("Banana");
                    ws1.Cells["B3"].PutValue("South");
                    ws1.Cells["C3"].PutValue(85);
                    ws1.Cells["A4"].PutValue("Cherry");
                    ws1.Cells["B4"].PutValue("East");
                    ws1.Cells["C4"].PutValue(60);

                    int tableIndex1 = ws1.ListObjects.Add(0, 0, 4, 3, true);
                    ListObject table1 = ws1.ListObjects[tableIndex1];
                    table1.DisplayName = "SalesTable";

                    // Second worksheet with another sample table
                    Worksheet ws2 = workbook.Worksheets.Add("EmployeeData");
                    ws2.Cells["A1"].PutValue("ID");
                    ws2.Cells["B1"].PutValue("Name");
                    ws2.Cells["C1"].PutValue("Dept");
                    ws2.Cells["A2"].PutValue(101);
                    ws2.Cells["B2"].PutValue("John");
                    ws2.Cells["C2"].PutValue("HR");
                    ws2.Cells["A3"].PutValue(102);
                    ws2.Cells["B3"].PutValue("Emma");
                    ws2.Cells["C3"].PutValue("IT");

                    int tableIndex2 = ws2.ListObjects.Add(0, 0, 3, 3, true);
                    ListObject table2 = ws2.ListObjects[tableIndex2];
                    table2.DisplayName = "EmployeeTable";

                    Console.WriteLine("Created sample workbook with two tables.");
                }

                // Use a predefined dark color (fallback if theme access is unavailable)
                Color dark2Color = Color.FromArgb(0, 0, 139); // DarkBlue
                Console.WriteLine($"Using Dark2 color: {dark2Color}");

                // Apply the border style to every table in every worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (ListObject table in sheet.ListObjects)
                    {
                        // Create a style with Dark2 color for all borders
                        Style borderStyle = workbook.CreateStyle();
                        borderStyle.Borders[BorderType.TopBorder].Color = dark2Color;
                        borderStyle.Borders[BorderType.BottomBorder].Color = dark2Color;
                        borderStyle.Borders[BorderType.LeftBorder].Color = dark2Color;
                        borderStyle.Borders[BorderType.RightBorder].Color = dark2Color;

                        // Use a thin line style for visibility
                        borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                        borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                        borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                        borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

                        // Apply the style to the table's data range (includes header)
                        Aspose.Cells.Range tableRange = table.DataRange;
                        tableRange.SetStyle(borderStyle);

                        Console.WriteLine($"Applied Dark2 border color to table \"{table.DisplayName}\" on sheet \"{sheet.Name}\".");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}