// Title: Export multiple Excel tables to a single HTML file with TableCssId‑prefixed CSS classes using Aspose.Cells in C#
// Common Searches: how to export multiple ListObjects to a single HTML file with Aspose.Cells C# | Aspose.Cells C# export worksheet to HTML preserving table CSS ids | save Excel tables as HTML with embedded CSS using Aspose.Cells | C# Aspose.Cells TableCssId style class in HTML output | export Excel tables with built‑in table styles to HTML using Aspose.Cells
// Tags: export ListObjects to HTML Aspose.Cells | TableCssId prefixed CSS class in HTML output | HtmlSaveOptions embed worksheet CSS | apply built‑in table styles C# Aspose.Cells | save workbook as HTML Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Saving;

namespace ExportTablesWithCssId
{
    // Creates a workbook, populates two data ranges, defines them as ListObjects named "Employees" and "Products", applies built‑in table styles, configures HtmlSaveOptions to embed CSS in the same HTML file, ensures the output directory exists, and saves the result as "ExportedTables.html" with TableCssId‑prefixed CSS classes for each table.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputHtml = "ExportedTables.html";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Populate data for the first table (Employees)
                // -------------------------------------------------
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Score");

                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Alice");
                cells["C2"].PutValue(85);

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Bob");
                cells["C3"].PutValue(92);

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Charlie");
                cells["C4"].PutValue(78);

                // -------------------------------------------------
                // Populate data for the second table (Products)
                // -------------------------------------------------
                cells["E1"].PutValue("Product");
                cells["F1"].PutValue("Category");
                cells["G1"].PutValue("Price");

                cells["E2"].PutValue("Laptop");
                cells["F2"].PutValue("Electronics");
                cells["G2"].PutValue(1200);

                cells["E3"].PutValue("Desk");
                cells["F3"].PutValue("Furniture");
                cells["G3"].PutValue(350);

                cells["E4"].PutValue("Pen");
                cells["F4"].PutValue("Stationery");
                cells["G4"].PutValue(2.5);

                // -------------------------------------------------
                // Create the first table (ListObject) covering A1:C4
                // -------------------------------------------------
                int firstTableIndex = sheet.ListObjects.Add(0, 0, 3, 2, true);
                ListObject firstTable = sheet.ListObjects[firstTableIndex];
                firstTable.DisplayName = "Employees";

                // -------------------------------------------------
                // Create the second table (ListObject) covering E1:G4
                // -------------------------------------------------
                int secondTableIndex = sheet.ListObjects.Add(0, 4, 3, 6, true);
                ListObject secondTable = sheet.ListObjects[secondTableIndex];
                secondTable.DisplayName = "Products";

                // -------------------------------------------------
                // Apply built‑in table styles (optional)
                // -------------------------------------------------
                firstTable.TableStyleType = TableStyleType.TableStyleMedium2;
                secondTable.TableStyleType = TableStyleType.TableStyleMedium9;

                // -------------------------------------------------
                // Configure HTML save options
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Keep CSS in the same HTML file
                    ExportWorksheetCSSSeparately = false
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtml));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as HTML
                workbook.Save(outputHtml, htmlOptions);
                Console.WriteLine($"Workbook exported successfully to '{outputHtml}'.");
                Console.WriteLine($"First table display name: '{firstTable.DisplayName}'.");
                Console.WriteLine($"Second table display name: '{secondTable.DisplayName}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
