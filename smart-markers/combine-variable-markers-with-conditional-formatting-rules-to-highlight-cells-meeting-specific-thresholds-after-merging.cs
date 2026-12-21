// Title: Create an Excel workbook with a merged smart‑marker showing total quantity and apply conditional formatting to highlight quantities over 100 using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge cells with a smart marker to display total quantity | how to apply conditional formatting to a column after processing smart markers in Aspose.Cells | C# example highlighting cells with values greater than 100 using Aspose.Cells | using WorkbookDesigner to bind a DataTable to a smart marker in Aspose.Cells | Aspose.Cells tutorial for adding merged smart markers and threshold formatting in .NET
// Tags: smart markers merged cells Aspose.Cells | WorkbookDesigner data source DataTable C# | conditional formatting numeric threshold Aspose.Cells | highlight quantity column Aspose.Cells | total quantity smart marker Aspose.Cells

using System;
using System.Data;
using System.Drawing;
using Aspose.Cells;

// The sample creates a workbook, fills a data sheet with items and quantities, adds a merged cell containing a smart‑marker that shows the total quantity, processes the marker with WorkbookDesigner, then applies a conditional formatting rule to the quantity column to highlight values greater than 100, and finally saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Path to save the resulting workbook
            const string outputPath = "VariableMarkersWithConditionalFormatting.xlsx";

            // 1. Create a new workbook and obtain the default worksheet
            Workbook workbook = new Workbook();
            Worksheet dataSheet = workbook.Worksheets[0];
            dataSheet.Name = "Data";

            // 2. Populate the data sheet with sample numeric values
            dataSheet.Cells["A1"].PutValue("Item");
            dataSheet.Cells["B1"].PutValue("Quantity");

            string[] items = { "Apple", "Banana", "Cherry", "Date", "Elderberry" };
            int[] quantities = { 120, 85, 150, 60, 200 };

            for (int i = 0; i < items.Length; i++)
            {
                dataSheet.Cells[i + 1, 0].PutValue(items[i]);      // Column A
                dataSheet.Cells[i + 1, 1].PutValue(quantities[i]); // Column B
            }

            // 3. Add a separate worksheet that will hold the variable marker
            Worksheet variablesSheet = workbook.Worksheets.Add("Variables");
            variablesSheet.Cells["A1"].PutValue("&=TotalQuantity");
            variablesSheet.Cells.Merge(0, 0, 1, 3); // Merge A1:C1

            // 4. Prepare a DataTable that supplies the variable value
            DataTable dt = new DataTable("Variables");
            dt.Columns.Add("TotalQuantity", typeof(int));

            int totalQuantity = 0;
            foreach (int q in quantities) totalQuantity += q;
            dt.Rows.Add(totalQuantity);

            // 5. Use WorkbookDesigner to process the smart marker
            WorkbookDesigner designer = new WorkbookDesigner(workbook)
            {
                VariablesWorksheetName = "Variables"
            };
            designer.SetDataSource(dt);
            designer.Process();

            // 6. Apply conditional formatting to highlight quantities > 100 in the Data sheet
            CellArea area = new CellArea
            {
                StartRow = 1,
                EndRow = items.Length,
                StartColumn = 1,
                EndColumn = 1
            };

            // Style for highlighted cells (light orange background)
            Style highlightStyle = workbook.CreateStyle();
            highlightStyle.ForegroundColor = Color.Orange;
            highlightStyle.Pattern = BackgroundType.Solid;

            // Add a new conditional formatting rule
            ConditionalFormattingCollection cfCollection = dataSheet.ConditionalFormattings;
            int cfIndex = cfCollection.Add();

            // The collection returns a FormatConditionCollection, not ConditionalFormatting
            FormatConditionCollection cf = cfCollection[cfIndex];
            cf.AddArea(area);

            // Condition: Cell value greater than 100
            int conditionIndex = cf.AddCondition(FormatConditionType.CellValue,
                                                 OperatorType.GreaterThan,
                                                 "100",
                                                 null);
            FormatCondition condition = cf[conditionIndex];
            condition.Style = highlightStyle;

            // 7. Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
