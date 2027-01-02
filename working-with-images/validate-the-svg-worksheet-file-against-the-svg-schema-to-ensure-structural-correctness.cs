using System;
using System.IO;
using System.Xml;
using System.Xml.Schema;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgValidationDemo
{
    class Program
    {
        // Simple event handler to capture validation errors
        private static void ValidationEventHandler(object sender, ValidationEventArgs e)
        {
            Console.WriteLine($"[Validation {e.Severity}] {e.Message}");
        }

        // Minimal SVG schema (full schema can be placed here; this excerpt validates core structure)
        private const string SvgSchema = @"<?xml version=""1.0"" encoding=""UTF-8""?>
<xs:schema xmlns:xs=""http://www.w3.org/2001/XMLSchema""
           targetNamespace=""http://www.w3.org/2000/svg""
           xmlns=""http://www.w3.org/2000/svg""
           elementFormDefault=""qualified"">
  <xs:element name=""svg"">
    <xs:complexType>
      <xs:sequence>
        <xs:any minOccurs=""0"" maxOccurs=""unbounded"" processContents=""lax""/>
      </xs:sequence>
      <xs:attribute name=""width"" type=""xs:string""/>
      <xs:attribute name=""height"" type=""xs:string""/>
      <xs:attribute name=""viewBox"" type=""xs:string""/>
      <xs:anyAttribute processContents=""lax""/>
    </xs:complexType>
  </xs:element>
</xs:schema>";

        static void Main(string[] args)
        {
            try
            {
                // -------------------------------------------------
                // 1. Create a simple workbook with sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";
                sheet.Cells["A1"].PutValue("Hello");
                sheet.Cells["B1"].PutValue("World");
                sheet.Cells["A2"].PutValue(123);
                sheet.Cells["B2"].PutValue(456);

                // -------------------------------------------------
                // 2. Render the worksheet to SVG using Aspose.Cells
                // -------------------------------------------------
                SvgImageOptions options = new SvgImageOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true,
                    FitToViewPort = true // Replaces the obsolete SVGFitToViewPort property
                };

                SheetRender renderer = new SheetRender(sheet, options);
                string svgContent;
                using (MemoryStream svgStream = new MemoryStream())
                {
                    try
                    {
                        renderer.ToImage(0, svgStream);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error during SVG rendering: {ex.Message}");
                        throw;
                    }

                    svgStream.Position = 0;
                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        svgContent = reader.ReadToEnd();
                    }
                }

                Console.WriteLine("=== Generated SVG Content ===");
                Console.WriteLine(svgContent);
                Console.WriteLine("=== End of SVG Content ===");

                // -------------------------------------------------
                // 3. Prepare XML schema set for SVG validation
                // -------------------------------------------------
                XmlSchemaSet schemaSet = new XmlSchemaSet();
                using (StringReader schemaReader = new StringReader(SvgSchema))
                {
                    XmlSchema schema = XmlSchema.Read(schemaReader, ValidationEventHandler);
                    schemaSet.Add(schema);
                }

                // -------------------------------------------------
                // 4. Validate the SVG string against the schema
                // -------------------------------------------------
                XmlReaderSettings settings = new XmlReaderSettings
                {
                    ValidationType = System.Xml.ValidationType.Schema,
                    Schemas = schemaSet,
                    DtdProcessing = DtdProcessing.Prohibit
                };
                settings.ValidationEventHandler += ValidationEventHandler;

                bool hasErrors = false;
                using (StringReader svgReader = new StringReader(svgContent))
                using (XmlReader xmlReader = XmlReader.Create(svgReader, settings))
                {
                    try
                    {
                        while (xmlReader.Read())
                        {
                            // Reading triggers validation
                        }
                    }
                    catch (XmlSchemaValidationException ex)
                    {
                        Console.WriteLine($"[Exception] {ex.Message}");
                        hasErrors = true;
                    }
                }

                // -------------------------------------------------
                // 5. Report validation result
                // -------------------------------------------------
                if (hasErrors)
                {
                    Console.WriteLine("SVG validation completed with errors.");
                }
                else
                {
                    Console.WriteLine("SVG validation succeeded. The document conforms to the SVG schema.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}