// Title: How to programmatically check a CheckBox on an Excel chart and confirm its Value using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set checkbox value on a worksheet chart | verify checkbox checked state after setting Value property in Aspose.Cells | add checkbox control near a chart and read its Value with Aspose.Cells .NET | link worksheet checkbox to a cell and get checked status using Aspose.Cells | sample code for checking a checkbox on an Excel chart with Aspose.Cells
// Tags: programmatic checkbox value assignment Aspose.Cells | checkbox control placement next to chart Aspose.Cells | retrieve checkbox checked property Aspose.Cells C# | worksheet checkbox linked cell handling Aspose.Cells | Excel chart with interactive checkbox Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace CheckBoxOnChartDemo
{
    // The example creates a workbook, adds a column chart, inserts a CheckBox control beside the chart, sets its text and linked cell, programmatically checks the box by assigning true to its Value property, reads back the Value to verify the checked state, writes the state to the linked cell, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Item 1");
                sheet.Cells["A3"].PutValue("Item 2");
                sheet.Cells["A4"].PutValue("Item 3");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(20);

                // 3. Add a column chart based on the data range A1:B4
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sample Column Chart";

                // 4. Add a CheckBox control near the chart (positioned on the worksheet)
                //    Parameters: upperLeftRow, upperLeftColumn, height (pixels), width (pixels)
                CheckBoxCollection checkBoxCollection = sheet.CheckBoxes;
                int checkBoxRow = 2;      // 0‑based row index
                int checkBoxColumn = 12;  // 0‑based column index – place it to the right of the chart
                int checkBoxHeight = 20;
                int checkBoxWidth = 100;

                int checkBoxIdx = checkBoxCollection.Add(checkBoxRow, checkBoxColumn, checkBoxHeight, checkBoxWidth);
                CheckBox checkBox = checkBoxCollection[checkBoxIdx];

                // 5. Configure the CheckBox
                checkBox.Text = "Accept Terms";
                checkBox.LinkedCell = "C1"; // optional linking to a cell

                // Use the Value property (bool) to set the checked state
                checkBox.Value = true; // programmatically check the box

                // 6. Verify that the CheckBox is indeed checked
                bool isChecked = checkBox.Value; // should be true
                Console.WriteLine($"CheckBox \"{checkBox.Text}\" checked state: {isChecked}");

                // 7. (Optional) Write the checked state back to the linked cell for visual confirmation
                if (!string.IsNullOrEmpty(checkBox.LinkedCell))
                {
                    sheet.Cells[checkBox.LinkedCell].PutValue(isChecked);
                }

                // 8. Save the workbook to demonstrate the result
                string outputPath = "CheckBoxOnChartDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
