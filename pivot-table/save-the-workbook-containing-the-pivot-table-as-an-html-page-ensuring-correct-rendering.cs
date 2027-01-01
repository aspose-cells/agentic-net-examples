// Title: Save an Aspose.Cells workbook with a pivot table as an HTML file using C#
// Common Searches: C# Aspose.Cells export pivot table to HTML file | How to generate HTML from a workbook that contains a pivot table in .NET | Aspose.Cells HtmlSaveOptions for rendering pivot tables in C# | Saving only the active worksheet with a pivot table as HTML using Aspose.Cells | Embedding images as Base64 when exporting an Aspose.Cells workbook to HTML | Create and export pivot table to HTML with Aspose.Cells .NET example
// Tags: Aspose.Cells pivot table HTML conversion | HtmlSaveOptions ExportImagesAsBase64 | export single worksheet Aspose.Cells | C# refresh pivot cache Aspose.Cells | save workbook as HTML Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Rendering;

namespace PivotTableHtmlExport
{
    // This C# example creates a workbook, populates it with sample sales data, adds a pivot table that summarizes sales and quantity by region and product, refreshes the pivot cache, configures HtmlSaveOptions (embedding images as Base64, exporting only the active worksheet, and showing grid lines), and saves the result as "PivotTable.html".
    class Program
    {
        static void Main(string[] args)
        {
            const string outputHtmlPath = "PivotTable.html";

            try
            {
                // 1. Create a new workbook and get the default worksheet
                Workbook workbook = new Workbook();
                Worksheet dataSheet = workbook.Worksheets[0];
                dataSheet.Name = "Data";

                // 2. Populate the worksheet with sample data
                dataSheet.Cells["A1"].PutValue("Region");
                dataSheet.Cells["B1"].PutValue("Product");
                dataSheet.Cells["C1"].PutValue("Sales");
                dataSheet.Cells["D1"].PutValue("Quantity");

                object[,] sampleData = new object[,]
                {
                    { "North", "Apple", 1200, 10 },
                    { "North", "Orange", 850, 8 },
                    { "South", "Apple", 950, 9 },
                    { "South", "Banana", 400, 5 },
                    { "East",  "Orange", 670, 7 },
                    { "West",  "Banana", 300, 4 }
                };

                for (int i = 0; i < sampleData.GetLength(0); i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2)
                    dataSheet.Cells[row, 0].PutValue(sampleData[i, 0]); // Region
                    dataSheet.Cells[row, 1].PutValue(sampleData[i, 1]); // Product
                    dataSheet.Cells[row, 2].PutValue(Convert.ToDouble(sampleData[i, 2])); // Sales
                    dataSheet.Cells[row, 3].PutValue(Convert.ToInt32(sampleData[i, 3])); // Quantity
                }

                // 3. Add a new worksheet that will host the pivot table
                Worksheet pivotSheet = workbook.Worksheets.Add("Pivot");
                string sourceRange = "Data!A1:D7";

                // 4. Add the pivot table using the modern overload (returns PivotTable directly)
                var ptOptions = new PivotTableCreateOptions(); // default options
                PivotTable pivotTable = pivotSheet.PivotTables.Add(sourceRange, 2, 0, ptOptions); // A3 => row 2, column 0

                // 5. Configure pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);      // Region
                pivotTable.AddFieldToArea(PivotFieldType.Column, 1);   // Product
                pivotTable.AddFieldToArea(PivotFieldType.Data, 2);     // Sales (sum)
                pivotTable.AddFieldToArea(PivotFieldType.Data, 3);     // Quantity (sum)

                // 6. Refresh and calculate the pivot table data
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // 7. Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportImagesAsBase64 = true,
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                };

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtmlPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 8. Save the workbook as an HTML page
                workbook.Save(outputHtmlPath, htmlOptions);

                Console.WriteLine($"Workbook with pivot table successfully saved as HTML to \"{outputHtmlPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating or saving the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
