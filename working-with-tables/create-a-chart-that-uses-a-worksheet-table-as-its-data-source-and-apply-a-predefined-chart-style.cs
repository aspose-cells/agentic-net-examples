// Title: Generate a column chart from a worksheet table and apply a built‑in chart style with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create column chart using ListObject as data source | how to bind chart series to table columns in Aspose.Cells .NET | apply built‑in chart style index to an Aspose.Cells chart programmatically | set chart title and style for a table‑based chart in Aspose.Cells C# | save workbook with chart sourced from worksheet table using Aspose.Cells
// Tags: column chart from worksheet table Aspose.Cells | set chart NSeries to ListObject column C# | apply built‑in chart style index Aspose.Cells | define ListObject table style Aspose.Cells | save workbook with chart Aspose.Cells Xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Tables;

// The example creates a new workbook, adds a worksheet table (ListObject) with sample data, inserts a column chart whose series and category data reference the table columns, applies a built‑in chart style (style index 2), sets a chart title, and saves the file as an XLSX workbook using Aspose.Cells for .NET.
public class Program
{
    public static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Populate data for the table.
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B4"].PutValue(30);
            sheet.Cells["A5"].PutValue("D");
            sheet.Cells["B5"].PutValue(40);

            // Create a table (ListObject) covering the data range A1:B5.
            // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
            int tableIndex = sheet.ListObjects.Add(0, 0, 4, 1, true);
            ListObject table = sheet.ListObjects[tableIndex];
            table.DisplayName = "SampleTable";
            table.ShowTableStyleFirstColumn = false;
            table.ShowTableStyleLastColumn = false;
            table.ShowTableStyleRowStripes = true;
            table.ShowTableStyleColumnStripes = false;
            // Apply a built‑in table style (optional).
            table.TableStyleType = TableStyleType.TableStyleMedium2;

            // Add a chart that uses the table as its data source.
            // Position the chart from row 7, column 0 to row 25, column 8.
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the chart's data source to the table's columns.
            // Value series: =SampleTable[Value]
            // Category (X‑axis) data: =SampleTable[Category]
            chart.NSeries.Add("=SampleTable[Value]", true);
            chart.NSeries.CategoryData = "=SampleTable[Category]";

            // Apply a predefined (built‑in) chart style.
            // Style indices range from 1 to 48; 2 is a common built‑in style.
            chart.Style = 2;

            // Optional: set a chart title.
            chart.Title.Text = "Sample Column Chart from Table";

            // Save the workbook.
            string outFile = "ChartFromTable.xlsx";
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
