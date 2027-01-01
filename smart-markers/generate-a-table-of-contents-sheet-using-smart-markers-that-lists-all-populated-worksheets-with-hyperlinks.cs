// Title: Create an Excel Table of Contents worksheet with clickable hyperlinks using Aspose.Cells smart markers in C#
// Common Searches: C# Aspose.Cells generate a Table of Contents sheet that links to each populated worksheet | How to use WorkbookDesigner and smart markers to build a TOC with hyperlinks in Excel | Aspose.Cells filter out empty worksheets when creating a Table of Contents | Convert smart marker output to HYPERLINK formulas with Aspose.Cells C# | Add a Table of Contents worksheet programmatically using Aspose.Cells smart markers
// Tags: WorkbookDesigner smart marker binding | Excel TOC worksheet creation | Aspose.Cells navigation hyperlink generation | exclude empty sheets Aspose.Cells | DataTable driven TOC Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

// The sample creates a workbook, adds several worksheets with data, builds a DataTable of non‑empty sheet names and HYPERLINK formulas, inserts a 'Table of Contents' sheet containing smart markers, processes them with WorkbookDesigner, converts the resulting text into actual hyperlink formulas, calculates the formulas, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. Create a workbook and add some sample worksheets with data.
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();

        // Worksheet 1
        Worksheet sheet1 = workbook.Worksheets[0];
        sheet1.Name = "Sales";
        sheet1.Cells["A1"].PutValue("Product");
        sheet1.Cells["B1"].PutValue("Quantity");
        sheet1.Cells["A2"].PutValue("Apple");
        sheet1.Cells["B2"].PutValue(120);
        sheet1.Cells["A3"].PutValue("Banana");
        sheet1.Cells["B3"].PutValue(85);

        // Worksheet 2
        Worksheet sheet2 = workbook.Worksheets.Add("Inventory");
        sheet2.Cells["A1"].PutValue("Item");
        sheet2.Cells["B1"].PutValue("Stock");
        sheet2.Cells["A2"].PutValue("Pen");
        sheet2.Cells["B2"].PutValue(500);
        sheet2.Cells["A3"].PutValue("Notebook");
        sheet2.Cells["B3"].PutValue(300);

        // Worksheet 3 (empty – should be ignored in TOC)
        Worksheet sheet3 = workbook.Worksheets.Add("EmptySheet");

        // -----------------------------------------------------------------
        // 2. Build a DataTable that will serve as the data source for the TOC.
        //    Only worksheets that contain at least one non‑empty cell are added.
        // -----------------------------------------------------------------
        DataTable tocTable = new DataTable("TOC");
        tocTable.Columns.Add("SheetName", typeof(string));
        tocTable.Columns.Add("LinkFormula", typeof(string));

        foreach (Worksheet ws in workbook.Worksheets)
        {
            // Determine if the worksheet has any populated cells.
            bool hasData = false;
            foreach (Cell cell in ws.Cells)
            {
                if (cell.Value != null && !string.IsNullOrEmpty(cell.StringValue))
                {
                    hasData = true;
                    break;
                }
            }

            if (hasData)
            {
                // Build a HYPERLINK formula that points to cell A1 of the target sheet.
                // The formula syntax: =HYPERLINK("#'SheetName'!A1","SheetName")
                string formula = $"=HYPERLINK(\"#'{ws.Name}'!A1\",\"{ws.Name}\")";
                tocTable.Rows.Add(ws.Name, formula);
            }
        }

        // -----------------------------------------------------------------
        // 3. Add a new worksheet that will become the Table of Contents.
        // -----------------------------------------------------------------
        Worksheet tocSheet = workbook.Worksheets.Add("Table of Contents");
        Cells tocCells = tocSheet.Cells;

        // Header row
        tocCells["A1"].PutValue("Worksheet");
        tocCells["B1"].PutValue("Link");

        // Place smart markers in the first data row (A2 and B2).
        // The markers will be expanded for each row in the TOC DataTable.
        tocCells["A2"].PutValue("&=TOC.SheetName");
        tocCells["B2"].PutValue("&=TOC.LinkFormula");

        // -----------------------------------------------------------------
        // 4. Use WorkbookDesigner to bind the DataTable and process smart markers.
        // -----------------------------------------------------------------
        WorkbookDesigner designer = new WorkbookDesigner(workbook);
        designer.SetDataSource(tocTable);
        designer.Process();

        // -----------------------------------------------------------------
        // 5. After processing, the LinkFormula column contains a formula string.
        //    Convert those strings into actual formulas so that hyperlinks work.
        // -----------------------------------------------------------------
        int startRow = 2; // Data starts at row index 1 (zero‑based) => Excel row 2
        int lastRow = tocSheet.Cells.MaxDataRow; // Last row that contains data after processing

        for (int row = startRow; row <= lastRow; row++)
        {
            Cell linkCell = tocSheet.Cells[row, 1]; // Column B (index 1)
            if (linkCell != null && linkCell.Value != null)
            {
                string formula = linkCell.StringValue;
                // Set the cell's formula (overwrites the plain text value)
                linkCell.Formula = formula;
            }
        }

        // Optional: calculate formulas so that the hyperlink text appears immediately.
        workbook.CalculateFormula();

        // -----------------------------------------------------------------
        // 6. Save the workbook.
        // -----------------------------------------------------------------
        string outputPath = Path.Combine(Environment.CurrentDirectory, "Workbook_With_TOC.xlsx");
        workbook.Save(outputPath, SaveFormat.Xlsx);
        Console.WriteLine($"Workbook saved to: {outputPath}");
    }
}
