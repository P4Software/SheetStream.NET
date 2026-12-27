namespace SheetStream.Tests;

/// <summary>
/// Which formulas are refused. Every case was opened in Excel 16 first: the refused ones made it reject the file (or, for
/// an unclosed parenthesis in a defined name, turn the name into #REF!), the accepted ones opened.
/// </summary>
public class FormulaSyntaxTests
{
    [Theory]
    [InlineData("A1*1,21", "1.21")]
    [InlineData("SUM(A1:B1)*1,21", "1.21")]
    [InlineData("(A1*1,21)", "1.21")]
    [InlineData("1,21*A1", "1.21")]
    [InlineData("1,21", "1.21")]
    [InlineData("A1*1,5%", "1.21")]
    [InlineData("A1*1, 21", "1.21")]
    [InlineData("IF(A1>0,(A1*1,21),0)", "1.21")]
    [InlineData("5,A1", "1.21")]
    [InlineData("SUM((A1,5))", "1.21")]
    [InlineData("SUM(A1,B1", "missing a closing )")]
    [InlineData("SUM((A1,B1)", "missing a closing )")]
    [InlineData("SUM((A1", "missing 2 closing )")]
    [InlineData("SUM(A1,B1))", "closes nothing")]
    [InlineData("A1)+(B1", "closes nothing")]
    [InlineData("A1+()", "nothing in them")]
    [InlineData("A1&\"abc", "closing \"")]
    [InlineData("'A!A1", "closing '")]
    [InlineData("SUM({1,2)", "closing }")]
    [InlineData("SUM(Stock[Qty)", "closing ]")]
    [InlineData("SUM({1,2)}", "missing a closing )")]
    [InlineData("SUM(A1])", "closes nothing")]
    public void MistakesExcelCannotOpen_AreRefusedEverywhere(string formula, string expected)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var red = wb.Styles.CreateDifferential(o => o.Font.Color = "#FF0000");
            var row = s.Row();
            Assert.Contains(expected, Assert.Throws<ArgumentException>(() => row.WriteFormula(formula)).Message);
            Assert.Throws<ArgumentException>(() => row.WriteFormula("=" + formula, 1.0));
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A3").Expression(formula, red));
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A3").CellValue(ConditionalOperator.Equal, formula, red));
            Assert.Throws<ArgumentException>(() => s.AddDataValidation("A1:A3").Custom(formula));
            // A name that is a plain reference gets its quotes from the library, which mends the stray one.
            if (formula[0] != '\'') Assert.Throws<ArgumentException>(() => wb.DefinedNames.Add("Total", formula));
            row.WriteCell(1); // The row is as it was.
            Assert.Throws<ArgumentException>(() => wb.Worksheets.Add("Random").Cells["A1"].Formula = formula);
        });
    }

    [Theory]
    [InlineData("SUM(A1*1,21)")] // Valid, though perhaps not what was meant.
    [InlineData("ROUND(A1/3,2)*1.21")]
    [InlineData("IF(A1>0,,5)")]
    [InlineData("SUM(A1,)")]
    [InlineData("SUM(A1,\n B1)")]
    [InlineData("A1,B1")]
    [InlineData("LARGE((A1:B1,A2:B2),1)")]
    [InlineData("SUM((OFFSET(A1,0,0),B1))")]
    [InlineData("SUM((1:1,2:2))")]
    [InlineData("SUM(($1:$1,$2:$2))")]
    [InlineData("SUM((Data!$1:$1,Data!$2:$2))")]
    [InlineData("SUM({1,5;2,5})")]
    [InlineData("COUNTA({\"}\",\"(\"})")]
    [InlineData("NOW()+PI( )")]
    [InlineData("LAMBDA(x,x+1)(5)")]
    [InlineData("LAMBDA(3)()")]
    [InlineData("A1&\"1,5 (\"\"x\"\"\"")]
    [InlineData("SUM('a (1,5''s'!A1:A2)")]
    [InlineData("SUM(Stock[Qty '[1,5'] (])")]
    [InlineData("IF(A1=#N/A,1,2)")]
    public void ValidFormulas_AreKeptAsTheyAre(string formula)
    {
        var bytes = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Data").Row().WriteFormula(formula));
        var output = new MemoryStream();
        using (var package = ExcelPackage.Edit(new MemoryStream(bytes), output, leaveOpen: true))
        {
            Assert.Equal(formula, package.Workbook.Worksheets.Edit("Data").Cells["A1"].Formula);
            package.Save();
        }
    }

    /// <summary>Formulas Excel 16 rejects the file for: a value or an operator is missing.</summary>
    public static TheoryData<string> Incomplete => new()
    {
        "A1+",
        "A1-",
        "A1*",
        "A1/",
        "A1^",
        "A1&",
        "A1=",
        "A1<",
        "A1>",
        "A1<=",
        "A1>=",
        "A1<>",
        "*A1",
        "/A1",
        "^A1",
        "&A1",
        "<A1",
        ">A1",
        "<>A1",
        "A1+*B1",
        "A1**B1",
        "A1*/B1",
        "A1&&B1",
        "A1==B1",
        "A1=>B1",
        "A1><B1",
        "A1=<B1",
        "A1< =B1",
        "A1> =B1",
        "A1< >B1",
        "SUM(A1+)",
        "SUM(A1+,B1)",
        "SUM(*A1)",
        "SUM(A1,*B1)",
        "(A1+)",
        "(*A1)",
        "A1+(",
        "-",
        "+",
        "%",
        "%A1",
        "A1:",
        "(A1:)",
        "SUM(A1:)",
        ":A1",
        "SUM(:B1)",
        "A1+%",
        "A1,",
        "SUM((A1,))",
        "(,A1)",
        "A1+,B1",
        "A1:*B1",
        "@",
        "A1:+B1",
        "A1 *",
        "A1*\n",
        "==A1",
        "=",
        "A1 5",
        "A1 \"x\"",
        "5 5",
        "(A1)B1",
        "\"x\"A1",
        "A1%5",
        "A1{1}",
        "A1\"x\"",
        "{1}A1",
        "{1}{2}",
        "\"x\" \"y\"",
        "A1 {1}",
        "A1%A1",
        "A1 .5",
        "SUM(A1)5",
        "SUM(A1)A1",
        "A1@",
        "(A1,B1,)",
        "SUM(-)",
        "SUM(A1,-)",
        "SUM(-,A1)",
        "A1,,B1",
        "1E+",
        "A1<>=B1",
        "A1<=>B1",
        "A1>>B1",
        "A1&\"x\"\"",
        "()",
        "TODAY()1",
        "SUM({1,2}{3})",
    };

    /// <summary>Formulas Excel 16 opens, however odd some of them look.</summary>
    public static TheoryData<string> Complete => new()
    {
        "=A1",
        "5%",
        "A1%%",
        "A1%+1",
        "5%*A1",
        "--A1",
        "+A1",
        "-A1",
        "A1++B1",
        "A1+-B1",
        "A1*-1",
        "A1*+1",
        "A1^-1",
        "A1--1",
        "A1=-1",
        "A1<>-1",
        "A1>=+1",
        "A1&-1",
        "1E+5",
        "1.5E-3*A1",
        "1e+5",
        "SUM(-A1,+B1)",
        "SUM(,A1)",
        "SUM(A1,,B1)",
        "-(A1)",
        "A1 * B1",
        "A1 * - B1",
        "A1 <> B1",
        "A1\n+\nB1",
        "A1:B1 B1:C1",
        "SUM(A1:B1 B1:C1)",
        "A1+\"x\"",
        "\"a\"=\"b\"",
        "'A'!A1*2",
        "{1,2}*2",
        "{-1,+2}",
        "IF(A1=\"\",\"-\",\"+\")",
        "(A1:B1)*2",
        "NOT(A1=B1)",
        "A1:INDEX(A1:C1,2)",
        "INDEX(A1:C1,1):C1",
        "A1=#N/A",
        "#REF!+1",
        "#REF!*2",
        "TRUE*1",
        ".5*A1",
        "5.*A1",
        "A1:B1:C1",
        "1:1*2",
        "$A$1*2",
        "@A1",
        "@A1*2",
        "2*@A1",
        "\"x\"\"y\"&A1",
        "A1(B1)",
        "(A1)(B1)",
        "A1 (B1)",
        "A1(5)",
        "A1:C1 1:1",
        "SUM(A1:C1 1:1)",
        "SUM(A1:C1 $1:$1)",
        "SUM(1:1 1:1)",
        "A1:C1 'A'!B1",
        "SUM('A'!A1:C1 'A'!B1)",
        "@+A1",
        "@(A1)",
        "-@A1",
        "@@A1",
        "@-A1",
        "A1 @B1",
        "A1:@B1",
        "NOT A1",
        "A1 AND B1",
        "1 1/2",
        "2026-01-05",
        "#DIV/0!",
        "#N/A*2",
        "IF(,,)",
        "IF(A1,)",
        "A1+ +B1",
        " A1",
        " =A1",
        "A1 ",
        "5:5",
        "A1.5",
        "TODAY()-1",
        "SUM(A1:C1)%",
        "-5%",
        "-\"5\"",
        "-{1,2}",
        "+\"x\"",
        "{-1}",
    };

    [Theory]
    [MemberData(nameof(Incomplete))]
    public void AMissingValueOrOperator_IsRefused(string formula)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            // The text goes in as a file would hold it. WriteFormula takes one "=" off the front.
            var row = wb.Worksheets.Add("Data").Row();
            Assert.Throws<ArgumentException>(() => row.WriteFormula("=" + formula));
        });
    }

    [Theory]
    [MemberData(nameof(Complete))]
    public void CompleteFormulas_AreAccepted(string formula)
    {
        var bytes = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Data").Row().WriteFormula("=" + formula));
        Assert.NotEmpty(bytes);
    }

    [Theory]
    [InlineData("A1+", "no value after the +")]
    [InlineData("SUM(A1,*B1)", "no value before the *")]
    [InlineData("A1*/B1", "no value after the *")]
    [InlineData("A1 5", "at character 4")]
    [InlineData("=", "is empty")]
    public void TheMessage_SaysWhatIsMissing_WhereverAFormulaIsGiven(string formula, string expected)
    {
        ExcelPackage.CreateBytes(wb =>
        {
            var s = wb.Worksheets.Add("Data");
            var red = wb.Styles.CreateDifferential(o => o.Font.Color = "#FF0000");
            Assert.Contains(expected, Assert.Throws<ArgumentException>(() => s.Row(1).WriteFormula(formula)).Message);
            Assert.Throws<ArgumentException>(() => s.AddConditionalFormatting("A1:A3").Expression(formula, red));
            Assert.Throws<ArgumentException>(() => s.AddDataValidation("A1:A3").Custom(formula));
            Assert.Contains(expected, Assert.Throws<ArgumentException>(() => wb.Worksheets.Add("Random").Cells["A1"].Formula = formula).Message);
        });
        Assert.Throws<ArgumentException>(() => ExcelPackage.CreateBytes(wb => wb.DefinedNames.Add("Total", formula == "=" ? "*1" : formula)));
    }

    [Fact]
    public void DeepNesting_IsBalancedCorrectly()
    {
        var deep = new string('(', 100) + "A1" + new string(')', 100);
        ExcelPackage.CreateBytes(wb =>
        {
            var row = wb.Worksheets.Add("Data").Row();
            row.WriteFormula(deep);
            Assert.Throws<ArgumentException>(() => row.WriteFormula(deep + ")"));
            Assert.Throws<ArgumentException>(() => row.WriteFormula("(" + deep));
        });
    }

    [Fact]
    public void AFormulaAlreadyInTheWorkbook_IsNotChecked()
    {
        var bytes = ExcelPackage.CreateBytes(wb => wb.Worksheets.Add("Data").Row().WriteFormula("SUM(A2,B2)").WriteCell(1));
        var damaged = new MemoryStream();
        damaged.Write(bytes, 0, bytes.Length);
        using (var zip = new System.IO.Compression.ZipArchive(damaged, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true))
        {
            string xml;
            using (var reader = new StreamReader(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open())) xml = reader.ReadToEnd();
            zip.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(xml.Replace("SUM(A2,B2)", "SUM(A2;B2"));
        }
        damaged.Position = 0;
        using var package = ExcelPackage.Edit(damaged, new MemoryStream(), leaveOpen: true);
        package.Workbook.Worksheets.Edit("Data").Cells["B1"].Value = 2;
        package.Save();
    }
}
