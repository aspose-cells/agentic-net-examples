using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook (lifecycle rule: create)
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet sheet = workbook.Worksheets[0];

        // Configure the right margin to ten points (RightMargin is measured in points)
        sheet.PageSetup.RightMargin = 10f; // 10 points

        // Save the workbook (lifecycle rule: save)
        workbook.Save("Result.xlsx");
    }
}