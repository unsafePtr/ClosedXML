using ClosedXML.Excel;
using NUnit.Framework;

namespace ClosedXML.Tests.Excel.CalcEngine;

[TestFixture]
public class NReferenceTests
{
    [TestCase("N(B1)", 99)]
    [TestCase("N(B1:C2)", 99)]
    [TestCase("N('Other'!C2)", 42)]
    public void NReadsTheReferencedColumn(string formula, double expected)
    {
        using var workbook = new XLWorkbook();
        var worksheet = workbook.AddWorksheet("Sheet");
        worksheet.Cell("A1").Value = 7;
        worksheet.Cell("B1").Value = 99;
        var other = workbook.AddWorksheet("Other");
        other.Cell("B2").Value = 7;
        other.Cell("C2").Value = 42;

        Assert.That(worksheet.Evaluate(formula).GetNumber(), Is.EqualTo(expected));
    }
}
