using System;
using System.Data;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a template workbook with a smart marker for the "Status" field
            Workbook templateWb = new Workbook();
            Worksheet ws = templateWb.Worksheets[0];
            ws.Name = "Data";

            // Header
            ws.Cells["A1"].PutValue("Status");

            // Smart marker rows (we will fill 4 rows)
            for (int i = 2; i <= 5; i++)
            {
                ws.Cells[$"A{i}"].PutValue("&=Status");
            }

            // 2. Add conditional formatting that will highlight cells based on the status value
            // The range to which the formatting applies (A2:A5)
            CellArea cfRange = new CellArea
            {
                StartRow = 1,   // zero‑based index (row 2 in Excel)
                StartColumn = 0,
                EndRow = 4,     // row 5 in Excel
                EndColumn = 0
            };

            // Create a ConditionalFormatting entry
            int cfIndex = ws.ConditionalFormattings.Add();
            // The collection returns a FormatConditionCollection for the added range
            FormatConditionCollection cf = ws.ConditionalFormattings[cfIndex];
            cf.AddArea(cfRange);

            // Style for "Completed"
            Style completedStyle = templateWb.CreateStyle();
            completedStyle.ForegroundColor = Color.LightGreen;
            completedStyle.Pattern = BackgroundType.Solid;

            // Style for "Pending"
            Style pendingStyle = templateWb.CreateStyle();
            pendingStyle.ForegroundColor = Color.LightYellow;
            pendingStyle.Pattern = BackgroundType.Solid;

            // Style for any other status
            Style otherStyle = templateWb.CreateStyle();
            otherStyle.ForegroundColor = Color.LightCoral;
            otherStyle.Pattern = BackgroundType.Solid;

            // Condition 1: Completed → Green background
            int completedIdx = cf.AddCondition(FormatConditionType.CellValue,
                OperatorType.Equal, "\"Completed\"", null);
            FormatCondition completedCondition = cf[completedIdx];
            completedCondition.Style = completedStyle;
            completedCondition.StopIfTrue = true; // stop further evaluation

            // Condition 2: Pending → Yellow background
            int pendingIdx = cf.AddCondition(FormatConditionType.CellValue,
                OperatorType.Equal, "\"Pending\"", null);
            FormatCondition pendingCondition = cf[pendingIdx];
            pendingCondition.Style = pendingStyle;
            pendingCondition.StopIfTrue = true; // stop further evaluation

            // Condition 3: Anything else → LightCoral background
            int otherIdx = cf.AddCondition(FormatConditionType.CellValue,
                OperatorType.NotEqual, "\"Completed\"", null);
            FormatCondition otherCondition = cf[otherIdx];
            otherCondition.Style = otherStyle;

            // 3. Prepare the data source (DataTable) with status values
            DataTable dt = new DataTable("StatusTable");
            dt.Columns.Add("Status", typeof(string));
            dt.Rows.Add("Completed");
            dt.Rows.Add("Pending");
            dt.Rows.Add("In Progress");
            dt.Rows.Add("Completed");

            // 4. Use WorkbookDesigner to process smart markers
            WorkbookDesigner designer = new WorkbookDesigner(templateWb);
            designer.SetDataSource(dt);
            designer.Process(); // fills the smart markers with data

            // 5. Validate that conditional formatting has been applied correctly
            Console.WriteLine("Validation Results:");
            bool allPassed = true;
            for (int row = 1; row <= 4; row++) // rows 2‑5 in Excel (zero‑based 1‑4)
            {
                Cell cell = ws.Cells[row, 0];
                string cellValue = cell.StringValue;
                Style style = cell.GetStyle();

                // Determine expected background color based on the value
                Color expectedColor;
                if (cellValue == "Completed")
                    expectedColor = Color.LightGreen;
                else if (cellValue == "Pending")
                    expectedColor = Color.LightYellow;
                else
                    expectedColor = Color.LightCoral;

                // Compare the actual foreground color (the background color is stored in ForegroundColor when Pattern = Solid)
                bool match = style.ForegroundColor.ToArgb() == expectedColor.ToArgb();

                Console.WriteLine($"Row {row + 1}: Value = \"{cellValue}\", " +
                                  $"Expected Color = {expectedColor.Name}, " +
                                  $"Actual Color = {style.ForegroundColor.Name} => {(match ? "PASS" : "FAIL")}");

                if (!match) allPassed = false;
            }

            // 6. Save the resulting workbook for manual inspection (optional)
            string outputPath = "ConditionalFormattingSmartMarkersResult.xlsx";
            templateWb.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\".");

            // 7. Final outcome
            Console.WriteLine("\nOverall Validation: " + (allPassed ? "SUCCESS" : "FAILURE"));
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}