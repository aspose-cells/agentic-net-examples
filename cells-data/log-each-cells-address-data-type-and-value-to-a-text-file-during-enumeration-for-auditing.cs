using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Load an existing workbook
        string workbookPath = "input.xlsx";
        Workbook workbook = new Workbook(workbookPath);

        // Prepare the audit log file
        string logPath = "CellAuditLog.txt";
        using (StreamWriter writer = new StreamWriter(logPath, false))
        {
            // Write header line
            writer.WriteLine("Address\tDataType\tValue");

            // Iterate through each worksheet
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Get the cells collection
                Cells cells = sheet.Cells;

                // Iterate through all used cells in the worksheet
                foreach (Cell cell in cells)
                {
                    // Get cell address (e.g., "A1")
                    string address = cell.Name;

                    // Get cell data type as string
                    string dataType = cell.Type.ToString();

                    // Get cell value as string (handle nulls)
                    string value = cell.Value != null ? cell.Value.ToString() : "null";

                    // Write the information to the log file
                    writer.WriteLine($"{address}\t{dataType}\t{value}");
                }
            }
        }

        // Optionally, inform the user that logging is complete
        Console.WriteLine($"Cell audit completed. Log saved to '{logPath}'.");
    }
}