using System;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        Workbook workbook = null;
        try
        {
            // Load workbook from a file if a path is supplied, otherwise create a sample workbook.
            if (args.Length > 0)
            {
                string inputPath = args[0];
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                // Create a workbook with data only in the first row (multiple columns) to trigger the warning.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                ws.Cells["A1"].PutValue("Header1");
                ws.Cells["B1"].PutValue("Header2");
                ws.Cells["C1"].PutValue("Header3");

                Console.WriteLine("No input file provided. Created a sample workbook with data only in the first row.");
            }

            // Iterate through each worksheet and evaluate MaxDataRow / MaxDataColumn.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // MaxDataRow and MaxDataColumn are zero‑based indexes.
                // They return -1 when the worksheet contains no data.
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;

                if (maxRow == 0 && maxCol > 0)
                {
                    Console.WriteLine(
                        $"WARNING: Worksheet \"{sheet.Name}\" has MaxDataRow = 0 but MaxDataColumn = {maxCol}. " +
                        "Data exists only in the first row across multiple columns.");
                }
                else
                {
                    Console.WriteLine(
                        $"Worksheet \"{sheet.Name}\": MaxDataRow = {maxRow}, MaxDataColumn = {maxCol}.");
                }
            }
        }
        catch (Exception ex)
        {
            // Do not hide failures – report them clearly.
            Console.Error.WriteLine($"ERROR: {ex.GetType().Name} - {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}