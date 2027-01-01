using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook (using the provided create rule)
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Get the target cell (e.g., B2) where the formula will be placed
        Cell targetCell = worksheet.Cells["B2"];

        // Insert a formula into the cell using PutValue with a formula string
        // Example formula: sum of range A1:A10
        targetCell.PutValue("=SUM(A1:A10)");

        // Save the workbook (using the provided save rule)
        workbook.Save("Result.xlsx");
    }
}