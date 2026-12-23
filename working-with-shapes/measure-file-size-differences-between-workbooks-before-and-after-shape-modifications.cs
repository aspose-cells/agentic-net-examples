using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Create a new workbook (empty)
        Workbook workbook = new Workbook();

        // Save the original workbook to a memory stream to capture its size
        using (MemoryStream beforeStream = new MemoryStream())
        {
            workbook.Save(beforeStream, SaveFormat.Xlsx);
            long sizeBefore = beforeStream.Length;

            // Add a shape to the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            // Example: add a rectangle shape
            Shape rectangle = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 1, 1, 0, 0, 100, 50);
            rectangle.Text = "Sample Shape";

            // Save the modified workbook to another memory stream
            using (MemoryStream afterStream = new MemoryStream())
            {
                workbook.Save(afterStream, SaveFormat.Xlsx);
                long sizeAfter = afterStream.Length;

                // Calculate the size difference
                long sizeDifference = sizeAfter - sizeBefore;

                // Output the results
                Console.WriteLine($"Size before modification: {sizeBefore} bytes");
                Console.WriteLine($"Size after modification: {sizeAfter} bytes");
                Console.WriteLine($"Difference: {sizeDifference} bytes");
            }
        }
    }
}