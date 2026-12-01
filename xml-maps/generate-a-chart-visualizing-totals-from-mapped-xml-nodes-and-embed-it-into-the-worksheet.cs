// Title: Create and embed a column chart of category totals from XML‑mapped data using Aspose.Cells in C#
// Common Searches: how to create a column chart from XML‑derived data using Aspose.Cells in C# | using SUMIF with Aspose.Cells ListObject to calculate totals per category | embed a chart into an Excel worksheet after mapping XML nodes with Aspose.Cells | C# example for parsing XML and visualizing totals in an Aspose.Cells chart | Aspose.Cells chart range formula for category totals from XML data
// Tags: Aspose.Cells create column chart from ListObject data | C# parse XML to worksheet table using Aspose.Cells | SUMIF formula with Aspose.Cells ListObject | embed chart in Excel workbook with Aspose.Cells C# | generate category totals chart from XML in Aspose.Cells

using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;

namespace AsposeCellsXmlChartDemo
{
    // The sample program builds a new workbook, parses hard‑coded XML containing Category and Amount elements, writes the data to a worksheet, creates an Excel ListObject for the raw data, adds SUMIF formulas to compute total amounts per distinct category, recalculates the workbook, and inserts a column chart that visualizes those totals before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            string outputPath = "XmlMappedChartDemo.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample XML data
                // -----------------------------------------------------------------
                string xmlData = @"
<Root>
    <Item>
        <Category>A</Category>
        <Amount>120</Amount>
    </Item>
    <Item>
        <Category>B</Category>
        <Amount>80</Amount>
    </Item>
    <Item>
        <Category>A</Category>
        <Amount>150</Amount>
    </Item>
    <Item>
        <Category>B</Category>
        <Amount>200</Amount>
    </Item>
    <Item>
        <Category>C</Category>
        <Amount>90</Amount>
    </Item>
</Root>";

                // -----------------------------------------------------------------
                // 2. Create a new workbook and obtain the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // -----------------------------------------------------------------
                // 3. Parse XML and fill data into the worksheet as a simple table
                // -----------------------------------------------------------------
                Cells cells = sheet.Cells;
                cells[0, 0].PutValue("Category");
                cells[0, 1].PutValue("Amount");

                XDocument doc = XDocument.Parse(xmlData);
                var items = doc.Descendants("Item")
                               .Select(x => new
                               {
                                   Category = (string)x.Element("Category"),
                                   Amount = (decimal?)x.Element("Amount") ?? 0m
                               })
                               .ToList();

                for (int i = 0; i < items.Count; i++)
                {
                    cells[i + 1, 0].PutValue(items[i].Category);
                    cells[i + 1, 1].PutValue(items[i].Amount);
                }

                // -----------------------------------------------------------------
                // 4. Add a summary area that calculates total amount per category
                // -----------------------------------------------------------------
                int summaryStartRow = items.Count + 3; // leave a blank row after data
                cells[summaryStartRow, 0].PutValue("Category");
                cells[summaryStartRow, 1].PutValue("Total Amount");

                string[] categories = items.Select(i => i.Category)
                                          .Distinct()
                                          .OrderBy(c => c)
                                          .ToArray();

                // Create an Excel table (ListObject) for the raw data to use in formulas
                int listObjectIndex = sheet.ListObjects.Add(0, 0, items.Count, 1, true);
                ListObject listObject = sheet.ListObjects[listObjectIndex];
                // Use DisplayName as the table name (Name property may be unavailable in some versions)
                listObject.DisplayName = "DataTable";

                for (int i = 0; i < categories.Length; i++)
                {
                    int row = summaryStartRow + i + 1;
                    cells[row, 0].PutValue(categories[i]);

                    // Formula: =SUMIF(DataTable[Category],"A",DataTable[Amount])
                    string tableName = listObject.DisplayName;
                    string formula = $"=SUMIF({tableName}[Category],\"{categories[i]}\",{tableName}[Amount])";
                    cells[row, 1].Formula = formula;
                }

                // Recalculate formulas so totals are materialized.
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Create a column chart visualizing the totals per category
                // -----------------------------------------------------------------
                try
                {
                    int chartRow = summaryStartRow;
                    int chartColumn = 3; // column D (zero‑based index)
                    int chartIndex = sheet.Charts.Add(ChartType.Column, chartRow, chartColumn, chartRow + 15, chartColumn + 7);
                    Chart chart = sheet.Charts[chartIndex];

                    int firstDataRow = summaryStartRow + 1;
                    int lastDataRow = summaryStartRow + categories.Length;

                    string categoryRange = $"'{sheet.Name}'!${CellIndex.ColumnLetter(0)}${firstDataRow + 1}:${CellIndex.ColumnLetter(0)}${lastDataRow + 1}";
                    string valueRange = $"'{sheet.Name}'!${CellIndex.ColumnLetter(1)}${firstDataRow + 1}:${CellIndex.ColumnLetter(1)}${lastDataRow + 1}";

                    chart.NSeries.Add(valueRange, true);
                    // Optional: set category data if supported
                    // chart.NSeries[0].CategoryData = categoryRange;

                    chart.Title.Text = "Total Amount per Category";
                    chart.ShowLegend = false;
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error creating chart: " + ex.Message);
                }

                // -----------------------------------------------------------------
                // 6. Save the workbook
                // -----------------------------------------------------------------
                // Ensure the directory exists
                string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error: " + ex.Message);
            }
        }
    }

    // Helper class to convert zero‑based column index to Excel column letters.
    static class CellIndex
    {
        public static string ColumnLetter(int columnIndex)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string result = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                result = letters[modulo] + result;
                dividend = (dividend - modulo) / 26;
            }

            return result;
        }
    }
}
