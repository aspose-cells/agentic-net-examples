// Title: Create a two‑level indentation style and apply it to selected cells in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set cell indentation to two levels for specific rows | How to apply a custom indent style to a range of cells with Aspose.Cells .NET | Create and reuse a style with IndentLevel property in Aspose.Cells for Excel | Auto‑fit column after applying indentation style using Aspose.Cells C# | Saving an indented nested list to XLSX with Aspose.Cells in .NET
// Tags: Aspose.Cells create indent style C# | set IndentLevel property Excel cell Aspose | apply style to specific cell addresses Aspose.Cells | auto‑fit column after styling Aspose.Cells | save workbook as XLSX Aspose.Cells .NET

using System;
using Aspose.Cells;
using System.Drawing;

namespace AsposeCellsIndentExample
{
    // Demonstrates how to create a style with IndentLevel = 2, configure left alignment and font, apply it to cells A3, A4, and A6, auto‑fit the first column, and save the workbook as NestedListIndent.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate a simple nested list.
                cells["A1"].PutValue("Task");
                cells["A2"].PutValue("Project Planning");
                cells["A3"].PutValue("Define Scope");
                cells["A4"].PutValue("Identify Stakeholders");
                cells["A5"].PutValue("Execution");
                cells["A6"].PutValue("Develop Features");

                // Create a style that indents two levels.
                Style indentStyle = workbook.CreateStyle();
                indentStyle.IndentLevel = 2;                     // Two indentation levels
                indentStyle.HorizontalAlignment = TextAlignmentType.Left;
                indentStyle.Font.Size = 11;
                indentStyle.Font.Name = "Calibri";

                // Apply the indent style to the sub‑items.
                string[] subItemAddresses = { "A3", "A4", "A6" };
                foreach (string address in subItemAddresses)
                {
                    Cell cell = cells[address];
                    cell.SetStyle(indentStyle);
                }

                // Auto‑fit the column width.
                worksheet.AutoFitColumn(0);

                // Save the workbook.
                string outputPath = "NestedListIndent.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
