using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;
using Aspose.Cells.Tables;

namespace PdfA3uWithXmlMetadata
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);
                cells["C2"].PutValue(0.5);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(20);
                cells["C3"].PutValue(0.3);

                // Add a total row with a formula
                cells["A4"].PutValue("Total");
                cells["B4"].Formula = "=SUM(B2:B3)";
                cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

                // -----------------------------------------------------------------
                // 2. Create an XML map (metadata) and associate it with the worksheet
                // -----------------------------------------------------------------
                string xmlSchema = @"
                    <xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>
                      <xs:element name='Products'>
                        <xs:complexType>
                          <xs:sequence>
                            <xs:element name='Product' maxOccurs='unbounded'>
                              <xs:complexType>
                                <xs:sequence>
                                  <xs:element name='Name' type='xs:string'/>
                                  <xs:element name='Quantity' type='xs:integer'/>
                                  <xs:element name='Price' type='xs:decimal'/>
                                </xs:sequence>
                              </xs:complexType>
                            </xs:element>
                          </xs:sequence>
                        </xs:complexType>
                      </xs:element>
                    </xs:schema>";

                // Add the XML map to the workbook
                int mapIndex = workbook.Worksheets.XmlMaps.Add(xmlSchema);
                XmlMap xmlMap = workbook.Worksheets.XmlMaps[mapIndex];

                // Create a ListObject (table) and bind it to the XML map
                int tableIndex = sheet.ListObjects.Add(0, 0, 4, 3, true);
                ListObject table = sheet.ListObjects[tableIndex];
                // The ListObject automatically uses the first XML map if only one exists

                // -----------------------------------------------------------------
                // 3. Prepare PDF save options
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑3u compliance
                    Compliance = PdfCompliance.PdfA3u
                };

                // Configure PDF security options to allow content extraction (accessibility)
                PdfSecurityOptions security = new PdfSecurityOptions
                {
                    // No passwords – PDF/A forbids encryption, but the object must exist to set the flag.
                    AccessibilityExtractContent = true,
                    // Allow content extraction and printing for accessibility purposes
                    ExtractContentPermission = true,
                    PrintPermission = true,
                    ModifyDocumentPermission = true,
                    FillFormsPermission = true
                };
                pdfOptions.SecurityOptions = security;

                // -----------------------------------------------------------------
                // 4. Add additional XML metadata to the PDF (XMP style)
                // -----------------------------------------------------------------
                workbook.BuiltInDocumentProperties.Title = "Sample PDF/A‑3u Document";
                workbook.BuiltInDocumentProperties.Subject = "Demonstration of PDF/A‑3u with XML metadata";
                workbook.BuiltInDocumentProperties.Keywords = "Aspose.Cells, PDF/A‑3u, XML metadata, accessibility";

                string customXmlMetadata = @"<metadata><creator>PdfA3uWithXmlMetadata Demo</creator><created>" +
                                            DateTime.UtcNow.ToString("o") +
                                            "</created></metadata>";
                workbook.CustomDocumentProperties.Add("XmlMetadata", customXmlMetadata);

                // -----------------------------------------------------------------
                // 5. Save the workbook as PDF/A‑3u
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "Output_PdfA3u_WithXmlMetadata.pdf");
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("PDF/A‑3u file saved successfully:");
                Console.WriteLine(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}