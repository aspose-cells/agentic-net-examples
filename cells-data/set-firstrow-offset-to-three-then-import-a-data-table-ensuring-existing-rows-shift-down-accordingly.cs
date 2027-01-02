using System;
using System.Data;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate some initial data in the worksheet (rows 0-4)
            cells["A1"].PutValue("Header1");
            cells["B1"].PutValue("Header2");
            cells["A2"].PutValue("R1C1");
            cells["B2"].PutValue("R1C2");
            cells["A3"].PutValue("R2C1");
            cells["B3"].PutValue("R2C2");
            cells["A4"].PutValue("R3C1");
            cells["B4"].PutValue("R3C2");
            cells["A5"].PutValue("R4C1");
            cells["B5"].PutValue("R4C2");

            // ------------------------------------------------------------
            // 1. Set firstRow offset to three (i.e., start importing at row index 3)
            //    In Aspose.Cells row indexes are zero‑based, so row index 3 corresponds to Excel row 4.
            // ------------------------------------------------------------
            int firstRowOffset = 3; // zero‑based index where the import will begin

            // ------------------------------------------------------------
            // 2. Create a DataTable that we want to import
            // ------------------------------------------------------------
            DataTable dt = new DataTable("SampleTable");
            dt.Columns.Add("ColA", typeof(string));
            dt.Columns.Add("ColB", typeof(string));
            dt.Columns.Add("ColC", typeof(string));

            dt.Rows.Add("A1", "B1", "C1");
            dt.Rows.Add("A2", "B2", "C2");
            dt.Rows.Add("A3", "B3", "C3");

            // ------------------------------------------------------------
            // 3. Ensure existing rows shift down accordingly.
            //    Insert enough rows at the target position before importing.
            // ------------------------------------------------------------
            int rowsToInsert = dt.Rows.Count; // number of rows we will import
            cells.InsertRows(firstRowOffset, rowsToInsert);

            // ------------------------------------------------------------
            // 4. Import the DataTable starting at the offset row.
            //    The first column (index 0) is used as the start column.
            // ------------------------------------------------------------
            // Use ImportData with ImportTableOptions to include column names.
            ImportTableOptions importOptions = new ImportTableOptions
            {
                IsFieldNameShown = true // import column headers
            };
            cells.ImportData(dt, firstRowOffset, 0, importOptions);

            // ------------------------------------------------------------
            // 5. Save the workbook to verify the result.
            // ------------------------------------------------------------
            string outputPath = "ImportWithOffsetAndShift.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}