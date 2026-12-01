// Title: Add a bold RichTextPortion to an existing plain‑text cell with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# apply bold formatting to a substring within a worksheet cell | how to use Cell.Characters to style part of cell text in .NET | add rich text portion with bold style to Excel cell using Aspose.Cells API | partial text formatting in Excel using Aspose.Cells for C# example | set bold on specific characters of a cell value with Aspose.Cells
// Tags: Aspose.Cells character range bold | RichTextPortion bold formatting .NET | Excel cell substring styling C# | apply bold to cell portion Aspose | partial text styling with Aspose.Cells

using System;
using Aspose.Cells;

namespace RichTextPortionDemo
{
    // Creates a workbook, writes "Plain text Bold Portion" to cell A1, calculates the start index and length of the "Bold Portion" substring, and uses the Cell.Characters(startIndex, length).Font.IsBold property to apply bold formatting to that portion before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Target cell that will contain plain text followed by a bold formatted portion
                Cell targetCell = worksheet.Cells["A1"];
                targetCell.PutValue("Plain text Bold Portion");

                // Apply bold formatting to the "Bold Portion" substring
                int startIndex = "Plain text ".Length; // 11
                int length = "Bold Portion".Length;    // 12

                // Use the Characters method to obtain the specific range and set bold
                targetCell.Characters(startIndex, length).Font.IsBold = true;

                // Save the workbook
                string outputPath = "RichTextPortionDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Cell A1 now contains plain text followed by a bold formatted portion.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
