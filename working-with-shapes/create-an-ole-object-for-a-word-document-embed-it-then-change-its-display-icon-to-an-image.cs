using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleWordEmbeddingDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the source Word document, the icon image, and the output Excel file.
            // Adjust these paths to point to valid files on your machine.
            string wordFilePath = "sample.docx";
            string iconFilePath = "icon.png";
            string outputFilePath = "OleWordWithIcon.xlsx";

            try
            {
                // Validate input files.
                if (!File.Exists(wordFilePath))
                    throw new FileNotFoundException($"Word document not found: {wordFilePath}");

                if (!File.Exists(iconFilePath))
                    throw new FileNotFoundException($"Icon image not found: {iconFilePath}");

                // Read the binary data of the Word document and the icon image.
                byte[] wordData = File.ReadAllBytes(wordFilePath);
                byte[] iconData = File.ReadAllBytes(iconFilePath);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add an OLE object placeholder using the icon image data.
                // Parameters: upper left row, upper left column, width, height, image data.
                int oleIndex = sheet.OleObjects.Add(5, 5, 120, 120, iconData);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Embed the actual Word document data.
                oleObject.ObjectData = wordData;

                // Configure the OLE object to be displayed as an icon.
                oleObject.DisplayAsIcon = true;

                // Set the path to the icon image that will be shown in Excel.
                // This can be an absolute or relative path; Excel will embed the image.
                oleObject.ImageSourceFullName = Path.GetFullPath(iconFilePath);

                // Optional: set a friendly label that appears when the icon is hovered.
                oleObject.Label = "Embedded Word Document";

                // Save the workbook.
                workbook.Save(outputFilePath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully created OLE object for Word document and saved to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them.
                Console.Error.WriteLine("An error occurred while creating the OLE object:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}