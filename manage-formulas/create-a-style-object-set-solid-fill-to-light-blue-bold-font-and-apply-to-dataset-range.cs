using System;
using System.Data;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsStyleDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a DataSet with sample data
                DataSet ds = new DataSet("SampleDataSet");
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("ID", typeof(int));
                dt.Columns.Add("Name", typeof(string));
                dt.Columns.Add("Department", typeof(string));
                dt.Columns.Add("Salary", typeof(double));

                dt.Rows.Add(1, "Alice", "HR", 55000);
                dt.Rows.Add(2, "Bob", "IT", 72000);
                dt.Rows.Add(3, "Charlie", "Finance", 68000);
                dt.Rows.Add(4, "Diana", "Marketing", 61000);

                ds.Tables.Add(dt);

                // 2. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 3. Import the DataTable into the worksheet manually (ImportDataTable not available)
                ImportDataTableToCells(dt, cells, 0, 0, includeHeaders: true);

                // 4. Determine the range that contains the imported data
                int startRow = 0; // A1
                int startColumn = 0;
                int totalRows = dt.Rows.Count + 1; // +1 for header row
                int totalColumns = dt.Columns.Count;

                // 5. Create a Style object and configure it
                Style style = workbook.CreateStyle();
                style.Pattern = BackgroundType.Solid;          // solid fill
                style.ForegroundColor = Color.LightBlue;      // light blue background
                style.Font.IsBold = true;                     // bold font

                // 6. Prepare a StyleFlag to apply all style attributes
                StyleFlag flag = new StyleFlag { All = true };

                // 7. Apply the style to the determined range (use fully qualified Range)
                Aspose.Cells.Range range = cells.CreateRange(startRow, startColumn, totalRows, totalColumns);
                range.ApplyStyle(style, flag);

                // 8. Save the workbook
                string outputPath = "StyledDataSet.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Imports a DataTable into the specified Cells collection.
        /// </summary>
        private static void ImportDataTableToCells(DataTable table, Cells cells, int startRow, int startColumn, bool includeHeaders)
        {
            int rowOffset = startRow;
            int colOffset = startColumn;

            // Write column headers if required
            if (includeHeaders)
            {
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    cells[rowOffset, colOffset + c].PutValue(table.Columns[c].ColumnName);
                }
                rowOffset++; // move to first data row
            }

            // Write data rows
            for (int r = 0; r < table.Rows.Count; r++)
            {
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    cells[rowOffset + r, colOffset + c].PutValue(table.Rows[r][c]);
                }
            }
        }
    }
}