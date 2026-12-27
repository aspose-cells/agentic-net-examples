using System;
using System.Data;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook that will act as the template.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("Name");
            cells["B1"].PutValue("Age");

            // Smart marker row for the detail list named "Employees"
            // The syntax "&=Employees.Name" tells the designer to repeat this row
            // for each item in the Employees list.
            cells["A2"].PutValue("&=Employees.Name");
            cells["B2"].PutValue("&=Employees.Age");

            // -----------------------------------------------------------------
            // 2. Prepare the data source with intentional gaps (empty rows).
            // -----------------------------------------------------------------
            DataTable dt = new DataTable("Employees");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));

            // Row 1 - valid data
            dt.Rows.Add("John", 30);
            // Row 2 - empty (gap)
            dt.Rows.Add(DBNull.Value, DBNull.Value);
            // Row 3 - valid data
            dt.Rows.Add("Alice", 25);
            // Row 4 - another empty gap
            dt.Rows.Add(DBNull.Value, DBNull.Value);
            // Row 5 - valid data
            dt.Rows.Add("Bob", 40);

            // -----------------------------------------------------------------
            // 3. Remove completely empty rows because older Aspose.Cells versions
            //    may not expose SmartMarkerOptions.IgnoreEmptyRows.
            // -----------------------------------------------------------------
            for (int i = dt.Rows.Count - 1; i >= 0; i--)
            {
                DataRow row = dt.Rows[i];
                bool isNameNull = row.IsNull("Name") || row["Name"] == DBNull.Value;
                bool isAgeNull = row.IsNull("Age") || row["Age"] == DBNull.Value;
                if (isNameNull && isAgeNull)
                {
                    dt.Rows.RemoveAt(i);
                }
            }

            // -----------------------------------------------------------------
            // 4. Configure WorkbookDesigner with the data source and process.
            // -----------------------------------------------------------------
            WorkbookDesigner designer = new WorkbookDesigner(workbook);
            designer.SetDataSource(dt);
            designer.Process();

            // -----------------------------------------------------------------
            // 5. Save the result and display a simple verification.
            // -----------------------------------------------------------------
            string outputPath = "SmartMarkerIgnoreEmptyRowsDemo.xlsx";

            // Ensure the directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine("Resulting data rows:");

            // Print the filled rows to the console for verification.
            for (int row = 1; row <= sheet.Cells.MaxDataRow; row++)
            {
                string name = sheet.Cells[row, 0].StringValue;
                string age = sheet.Cells[row, 1].StringValue;
                Console.WriteLine($"Row {row + 1}: Name = '{name}', Age = '{age}'");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}