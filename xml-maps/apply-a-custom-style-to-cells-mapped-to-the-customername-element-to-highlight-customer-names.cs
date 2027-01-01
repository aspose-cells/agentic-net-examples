using System;
using System.IO;
using System.Xml.Linq;
using Aspose.Cells;
using System.Drawing;

namespace ApplyCustomStyleToCustomerNames
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input XML file and the output Excel file.
            // Adjust these paths as needed for your environment.
            string xmlFilePath = "customers.xml";
            string outputExcelPath = "CustomerNamesStyled.xlsx";

            // Verify that the XML file exists.
            if (!File.Exists(xmlFilePath))
            {
                Console.WriteLine($"Error: XML file not found at '{Path.GetFullPath(xmlFilePath)}'.");
                return;
            }

            try
            {
                // Load the XML document.
                XDocument xmlDoc = XDocument.Load(xmlFilePath);

                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Create a custom style that will be applied to the name cells.
                // The style highlights the cell with a light yellow background and bold font.
                Style nameStyle = workbook.CreateStyle();
                nameStyle.Pattern = BackgroundType.Solid;
                nameStyle.ForegroundColor = Color.LightYellow;
                nameStyle.Font.IsBold = true;
                nameStyle.Font.Color = Color.DarkBlue;

                // Optional: define a StyleFlag if you want to apply only specific attributes.
                // In this case we apply the whole style, so a flag is not required.

                // Write a header.
                cells[0, 0].PutValue("Customer Name");
                cells[0, 0].SetStyle(nameStyle); // Apply style to header as well.

                // Iterate over all <Name> elements that are children of <Customer>.
                // The XPath equivalent is /Customer/Name, but using LINQ to XML we can filter accordingly.
                int currentRow = 1; // Start after header.
                foreach (XElement nameElement in xmlDoc.Descendants("Customer"))
                {
                    XElement nameNode = nameElement.Element("Name");
                    if (nameNode != null)
                    {
                        // Put the name value into column A of the current row.
                        Cell cell = cells[currentRow, 0];
                        cell.PutValue(nameNode.Value);

                        // Apply the custom style to highlight the name.
                        cell.SetStyle(nameStyle);

                        currentRow++;
                    }
                }

                // Auto‑fit the column width for better appearance.
                worksheet.AutoFitColumn(0);

                // Save the workbook.
                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputExcelPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the XML or creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}