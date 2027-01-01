using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        // Load the workbook that contains a linked shape image
        Workbook workbook = new Workbook("LinkedShape.xlsx");

        // Refresh all linked objects (including the linked image) so the latest image is used
        workbook.RefreshAll();

        // Export the refreshed workbook to PDF
        workbook.Save("LinkedShape_Updated.pdf", SaveFormat.Pdf);

        // Basic verification that the PDF was created and is not empty
        if (File.Exists("LinkedShape_Updated.pdf") && new FileInfo("LinkedShape_Updated.pdf").Length > 0)
        {
            Console.WriteLine("PDF generated successfully with the updated linked shape image.");
        }
        else
        {
            Console.WriteLine("PDF generation failed or the file is empty.");
        }
    }
}