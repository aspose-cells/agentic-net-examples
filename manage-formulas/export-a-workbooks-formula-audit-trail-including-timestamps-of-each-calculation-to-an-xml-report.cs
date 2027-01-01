using System;
using System.IO;
using System.Linq;
using System.Xml.Linq;
using Aspose.Cells;

namespace FormulaAuditTrailExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook with some data and formulas.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate sample data
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);
                cells["B1"].PutValue(5);
                cells["B2"].PutValue(15);
                cells["B3"].PutValue(25);

                // Add formulas that reference the data
                cells["C1"].Formula = "=A1+B1";
                cells["C2"].Formula = "=A2*B2";
                cells["C3"].Formula = "=SUM(A1:A3)";
                cells["D1"].Formula = "=AVERAGE(B1:B3)";
                cells["E1"].Formula = "=IF(A1>5,\"High\",\"Low\")";

                // -----------------------------------------------------------------
                // 2. Calculate all formulas.
                // -----------------------------------------------------------------
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 3. Build an XML document that contains the audit trail.
                //    Each entry records the cell address, formula, calculated value,
                //    and a timestamp of when the audit entry was created.
                // -----------------------------------------------------------------
                var auditEntries = sheet.Cells
                    .Cast<Cell>()                                   // Cells implements non‑generic IEnumerable
                    .Where(c => !string.IsNullOrEmpty(c.Formula)) // Filter only formula cells
                    .Select(c => new XElement("Entry",
                        new XAttribute("Cell", c.Name),
                        new XAttribute("Timestamp", DateTime.UtcNow.ToString("o")),
                        new XElement("Formula", c.Formula),
                        new XElement("Value", c.Value?.ToString() ?? string.Empty)));

                XDocument xmlDoc = new XDocument(
                    new XElement("FormulaAuditTrail", auditEntries)
                );

                // -----------------------------------------------------------------
                // 4. Save the XML report to disk.
                // -----------------------------------------------------------------
                string xmlOutputPath = "FormulaAuditTrail.xml";
                xmlDoc.Save(xmlOutputPath);

                Console.WriteLine($"Formula audit trail has been exported to '{Path.GetFullPath(xmlOutputPath)}'.");
                Console.WriteLine("Sample of the generated XML:");
                Console.WriteLine((xmlDoc.Declaration?.ToString() ?? string.Empty) + Environment.NewLine + xmlDoc);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}