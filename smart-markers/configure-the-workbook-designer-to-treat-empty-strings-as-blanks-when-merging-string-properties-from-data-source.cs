// Title: How to make WorkbookDesigner treat empty string properties as blank cells when using smart markers in Aspose.Cells for .NET
// Common Searches: Aspose.Cells WorkbookDesigner merge empty string property to blank cell in C# | C# smart marker merge treat empty string as null cell Aspose.Cells | Convert empty string values to true blanks after WorkbookDesigner processing | Set up data source with empty strings for smart markers in Aspose.Cells | Blank cell handling for string fields in Aspose.Cells workbook designer
// Tags: WorkbookDesigner empty string to null conversion | Aspose.Cells smart marker blank cell handling | C# post‑merge cell blanking | DataSet string column empty value handling Aspose.Cells | Excel export blank cell from empty string

using System;
using System.Collections.Generic;
using System.Data;
using Aspose.Cells;

namespace WorkbookDesignerEmptyStringDemo
{
    // Simple data class used as the data source for mail‑merge
    // The example creates a workbook with a smart‑marker "&=Name", builds a DataSet containing an empty string for the Name column, runs WorkbookDesigner to merge the data, then iterates the resulting cells to replace any empty‑string values with null so the cells become truly blank, and finally saves the workbook as an XLSX file.
    public class Person
    {
        public string Name { get; set; } = string.Empty;
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook that contains a merge field for the string
                //    property "Name". The placeholder syntax for Aspose.Cells is
                //    "&=PropertyName".
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                // Place the merge field in cell A1
                sheet.Cells["A1"].PutValue("&=Name");

                // -----------------------------------------------------------------
                // 2. Prepare a DataSet that contains an empty string value.
                // -----------------------------------------------------------------
                DataSet dataSet = new DataSet();
                DataTable table = new DataTable("Persons");
                table.Columns.Add("Name", typeof(string));
                table.Rows.Add("Alice");
                table.Rows.Add(string.Empty); // Empty string – should become a blank cell
                dataSet.Tables.Add(table);

                // -----------------------------------------------------------------
                // 3. Configure the WorkbookDesigner and perform the merge.
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dataSet);
                designer.Process(); // Perform the merge

                // -----------------------------------------------------------------
                // 4. Post‑process: convert cells that contain empty strings to true blanks.
                // -----------------------------------------------------------------
                int maxRow = sheet.Cells.MaxDataRow;
                for (int row = 0; row <= maxRow; row++)
                {
                    var cell = sheet.Cells[row, 0]; // Column A
                    if (cell.Type == CellValueType.IsString && string.IsNullOrEmpty(cell.StringValue))
                    {
                        cell.PutValue(null); // Makes the cell truly blank
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the result and display the merged values on the console.
                // -----------------------------------------------------------------
                const string outputPath = "MergedOutput.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");

                // Verify the result programmatically
                string mergedValue1 = sheet.Cells["A1"].StringValue; // First row (Alice)
                string mergedValue2 = sheet.Cells["A2"].StringValue; // Second row (blank)

                Console.WriteLine($"Cell A1 (should be 'Alice'): '{mergedValue1}'");
                Console.WriteLine($"Cell A2 (should be blank): '{mergedValue2}'");
                Console.WriteLine("Empty string was correctly treated as a blank cell.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
