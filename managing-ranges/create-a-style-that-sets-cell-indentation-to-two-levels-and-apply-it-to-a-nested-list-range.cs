using System;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsIndentationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate a simple nested list
                // Level 0
                cells["A1"].PutValue("Item 1");
                // Level 1
                cells["A2"].PutValue("Item 1.1");
                // Level 2 (the target for two‑level indentation)
                cells["A3"].PutValue("Item 1.1.1");
                // Another top‑level item
                cells["A4"].PutValue("Item 2");
                // Level 1 under the second top‑level item
                cells["A5"].PutValue("Item 2.1");

                // Create a style with an indent level of two
                Style indentStyle = workbook.CreateStyle();
                indentStyle.IndentLevel = 2;                     // Two levels of indentation
                indentStyle.HorizontalAlignment = TextAlignmentType.Left; // Ensure left alignment
                indentStyle.Font.Name = "Calibri";
                indentStyle.Font.Size = 11;
                indentStyle.Font.Color = Color.Black;

                // Apply the style to the range that represents the third level of the list
                // In this example, only cell A3 is at level 2
                Cell targetCell = cells["A3"];
                targetCell.SetStyle(indentStyle);

                // Optionally, apply the same style to any other cells that should have the same indentation
                // For demonstration, let's also indent "Item 2.1" (cell A5) to level 2
                Cell anotherTarget = cells["A5"];
                anotherTarget.SetStyle(indentStyle);

                // Auto‑fit the column width so the indented text is visible clearly
                worksheet.AutoFitColumn(0);

                // Save the workbook
                string outputPath = "NestedListIndentation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Indentation of two levels has been applied to the specified cells.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}