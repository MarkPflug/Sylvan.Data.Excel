using System;
using System.IO;
using System.IO.Compression;
using Xunit;

[assembly: CaptureConsole]

namespace Sylvan.Data.Excel;

public class CustomTests
{
	[Fact]
	public void Strict()
	{
		using var edr = ExcelDataReader.Create("Data/Strict.xlsx");
		Assert.Equal("Sheet1", edr.WorksheetName);

		Assert.Equal("a", edr.GetName(0));
		Assert.Equal("b", edr.GetName(1));
		Assert.Equal("c", edr.GetName(2));

		Assert.True(edr.Read());
		Assert.Equal(1, edr.GetInt32(0));
		Assert.Equal("alpha", edr.GetString(1));
		Assert.Equal(new DateTime(2022, 1, 2), edr.GetDateTime(2));
		Assert.True(edr.Read());
		Assert.True(edr.Read());
		Assert.True(edr.Read());
		Assert.False(edr.Read());
	}


	[Fact]
	public void BadSlash()
	{
		// This file contains package relations that use absolute rooted paths instead of relative paths.
		// "/xl/workbook.xml" vs "xl/workbook.xml"
		// This was causing the issues with the code that locates the package parts 
		TestSlash("Data/sample_file_bad.xlsx");
	}

	[Fact]
	public void GoodSlash()
	{
		TestSlash("Data/sample_file_good.xlsx");
	}

	void TestSlash(string file)
	{
		using var reader = ExcelDataReader.Create(file);

		var b = reader.TryOpenWorksheet("MasterInvoice_Detailed_XLSX");
		Assert.True(b);
	}

	[Fact]
	public void InlineString()
	{
		// This tests the behavior of cells that use inlineString.
		// Excel doesn't create these files, as it will always put strings in the shared strings table.
		// I believe Apache POI (and maybe NPOI) will create such files though.
		var reader = XlsxBuilder.Create(TestData.InlineString);

		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("b", reader.GetString(1));
		Assert.Equal("c", reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void InlineStringEmpty()
	{
		// Tests other odd cases with inlineString
		var reader = XlsxBuilder.Create(TestData.InlineStringEmpty);

		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("", reader.GetString(1));
		Assert.Equal("", reader.GetString(2));
		Assert.Equal("d", reader.GetString(3));
		Assert.False(reader.Read());
	}

	[Fact]
	public void SharedStringRich()
	{
		// Tests formatted shared string text
		var reader = XlsxBuilder.Create(TestData.WorksheetRich, TestData.SharedStringRich);

		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("abc", reader.GetString(1));
		Assert.Equal("c", reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void MissingStyle()
	{
		// Tests formatted shared string text
		var reader = XlsxBuilder.Create(TestData.UnknownFormat);

		Assert.True(reader.Read());
		Assert.Equal("1", reader.GetString(0));
		Assert.Equal("2", reader.GetString(1));
		Assert.Equal("3", reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void EmptyNumeric()
	{
		// Tests formatted shared string text
		var reader = XlsxBuilder.Create(TestData.EmptyNumeric);

		Assert.True(reader.Read());
		Assert.True(reader.IsDBNull(0));
		Assert.True(reader.IsDBNull(1));
		Assert.True(reader.IsDBNull(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void EmptySharedStringValue()
	{
		// Test a degenerate case produced by AG grid export to Excel.
		var reader = XlsxBuilder.Create(TestData.EmptyValue, TestData.SharedStringSimple);
		Assert.True(reader.Read());
		// <v>0</v>
		Assert.Equal("a", reader.GetString(0));
		//<v></v> 
		Assert.True(reader.IsDBNull(1));
		Assert.Equal(string.Empty, reader.GetString(1));
		//<v/> 
		Assert.True(reader.IsDBNull(2));
		Assert.Equal(string.Empty, reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void EmptyString()
	{
		// Test a reading values where a string is represented with an empty element.
		// this happens when formula calculation produce empty values
		var reader = XlsxBuilder.Create(TestData.EmptyString);
		Assert.True(reader.Read());
		Assert.False(reader.IsDBNull(0));
		Assert.Equal("a", reader.GetString(0));
		// <v/>
		Assert.True(reader.IsDBNull(1));
		Assert.Equal("", reader.GetString(1));
		// <v></v> 
		Assert.True(reader.IsDBNull(2));
		Assert.Equal("", reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void NoCountStyle()
	{
		// Test reading file produced by JasperReports, which doesn't write the count attribute
		// on xfCells

		var reader = XlsxBuilder.Create(TestData.EmptyString, null, TestData.NoCountStyle);
		// implicit assert that creating the reader doesn't throw.
		Assert.NotNull(reader);
	}

	[Fact]
	public void StrictDateTime()
	{
		// test "strict" ooxml where DateTime values are written as iso8601 format
		var reader = XlsxBuilder.Create(TestData.StrictDateTime, null, TestData.StrictDateTimeStyle, o => o.Schema = ExcelSchema.NoHeaders);
		Assert.True(reader.Read());


		Assert.Equal("2000-01-01T00:00:00.333", reader.GetString(0));
		Assert.Equal("2000-01-01T00:00:00.667", reader.GetString(1));
		Assert.Equal("2000-01-01T00:00:01", reader.GetString(2));
		Assert.Equal("2000-01-01T00:00:00.111", reader.GetString(3));
		Assert.Equal("2000-01-01T00:00:00.11", reader.GetString(4));
		Assert.Equal("2000-01-01T00:00:00.012", reader.GetString(5));
	}

	[Fact]
	public void NoCountSharedStrings()
	{
		// Test reading file produced by Crystal Reports, which doesn't write the
		// count/unique attribute on the shared strings table

		var reader = XlsxBuilder.Create(TestData.NoCountSSTWS, TestData.NoCountSST);
		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("b", reader.GetString(1));
		Assert.False(reader.Read());
	}

	[Fact]
	public void BadCountSharedStrings()
	{
		var reader = XlsxBuilder.Create(TestData.BadCountSSTWS, TestData.BadCountSST);
		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("b", reader.GetString(1));
		Assert.False(reader.Read());
	}

	[Fact]
	public void EmptyInlineStr()
	{
		// Test reading file produced by JasperReports, which writes inlineStr values
		// that are empty elements.

		var reader = XlsxBuilder.Create(TestData.InlineStringEmpty2);
		Assert.True(reader.Read());
		Assert.Equal(3, reader.RowFieldCount);
		Assert.Equal(string.Empty, reader.GetString(0));
		Assert.Equal(ExcelDataType.Null, reader.GetExcelDataType(0));
		Assert.Equal(string.Empty, reader.GetString(1));
		Assert.Equal(ExcelDataType.Null, reader.GetExcelDataType(1));
		Assert.Equal("c", reader.GetString(2));
		Assert.True(reader.Read());
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("b", reader.GetString(1));
		Assert.Equal("c", reader.GetString(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void EmptyTrailingRow()
	{
		// In the case that there is a trailing row that references empty strings
		// we will read it as a valid row. This should be uncommon enough that it won't affect anyone
		// in practice.

		var reader = XlsxBuilder.Create(TestData.EmptySSTrailingRow, TestData.SharedStringEmpty);
		Assert.True(reader.Read());
		Assert.Equal(3, reader.RowFieldCount);
		Assert.Equal("a", reader.GetString(0));
		Assert.Equal("a", reader.GetString(1));

		Assert.True(reader.Read());

		for (int i = 0; i < reader.RowFieldCount; i++)
		{
			Assert.True(reader.IsDBNull(i));
			Assert.Equal("", reader.GetString(i));

		}

		Assert.False(reader.Read());
	}

	[Fact]
	public void DateFormat()
	{
		var edr = XlsxBuilder.Create(
			TestData.DateFormatData,
			null,
			TestData.DateFormatStyle,
			o => o.DateTimeFormat = "dd/MM/yyyy"
			);

		Assert.True(edr.Read());

		Assert.Equal(new DateTime(2022, 6, 9), edr.GetDateTime(0));
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal("2022-06-09", edr.GetValue(0));

		Assert.Equal(new DateTime(2022, 6, 9), edr.GetDateTime(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(1));
		Assert.Equal("09/06/2022", edr.GetValue(1));

	}

	[Fact]
	public void DateFormat2()
	{
		var schema = Schema.Parse("a:date,b:date{dd/MM/yyyy}");
		var edr = XlsxBuilder.Create(
			TestData.DateFormatData,
			null,
			TestData.DateFormatStyle,
			o => o.Schema = new ExcelSchema(false, schema)
			);

		Assert.True(edr.Read());

		var value = new DateTime(2022, 6, 9);

		Assert.Equal(value, edr.GetDateTime(0));
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		// applying a schema returns a DateTime value
		Assert.Equal(value, edr.GetValue(0));

		Assert.Equal(new DateTime(2022, 6, 9), edr.GetDateTime(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(1));
		Assert.Equal(value, edr.GetValue(1));
	}

	[Fact]
	public void WhitespaceSharedStrings()
	{
		var r = XlsxBuilder.Create(TestData.WSSheet, TestData.WSSharedString, null, o => o.Schema = ExcelSchema.NoHeaders);

		Assert.True(r.Read());
		Assert.Equal(" a ", r.GetString(0));
		Assert.Equal("b", r.GetString(1));
		Assert.Equal(" a ", r.GetString(2));
		Assert.Equal("b", r.GetString(3));
		Assert.Equal(" a ", r.GetString(4));
		Assert.Equal("b", r.GetString(5));
	}

	[Fact]
	public void MalformedCellRef()
	{
		using var r = XlsxBuilder.Create(TestData.MalformedRef, null, null, o => o.Schema = ExcelSchema.NoHeaders);
		r.Read();
		Assert.Equal(0, r.GetInt32(0));
		// the cell reference "/1" is broken
		// and will be interpreted as the "next" cell instead.
		Assert.Equal(1, r.GetInt32(1));
	}

	[Fact]
	public void Phonetic()
	{
		using var r = XlsxBuilder.Create(TestData.Phonetic, TestData.PhoneticSST, null, o => o.Schema = ExcelSchema.NoHeaders);
		r.Read();
		Assert.Equal("NAME", r.GetString(0));
		Assert.Equal("A", r.GetString(1));
		Assert.Equal("C,D", r.GetString(2));
	}

	[Fact]
	public void SharedStringAfterPhoneticRun()
	{
		// No phoneticPr or whitespace between the last run and the next shared string.
		const string sst =
			"<sst><si><t>田中</t><rPh sb='0' eb='2'><t>タナカ</t></rPh></si>" +
			"<si><t>C</t></si><si><t>D</t></si></sst>";

		using var r = XlsxBuilder.Create(TestData.Phonetic, sst);
		Assert.True(r.Read());
		Assert.Equal("田中", r.GetString(0));
		Assert.Equal("C", r.GetString(1));
		Assert.Equal("D", r.GetString(2));
	}

	[Theory]
	[InlineData("<si><t/></si>")]
	[InlineData("<si/>")]
	public void SharedStringAfterMultiplePhoneticRuns(string emptyString)
	{
		var sst =
			"<sst><si><r><t>田</t></r><r><t>中</t></r>" +
			"<rPh sb='0' eb='1'><t>タ</t></rPh><rPh sb='1' eb='2'><t>ナカ</t></rPh></si>" +
			emptyString + "<si><t>D</t></si></sst>";

		using var r = XlsxBuilder.Create(TestData.Phonetic, sst);
		Assert.True(r.Read());
		// Load the last string first, then read the cached entries.
		Assert.Equal("D", r.GetString(2));
		Assert.Equal("田中", r.GetString(0));
		Assert.Equal("", r.GetString(1));
	}

	[Fact]
	public void BadNumeric()
	{
		var reader = XlsxBuilder.Create(TestData.BadNumeric, opts: o => o.Schema = ExcelSchema.NoHeaders);

		reader.Read();
		// says it's numeric
		Assert.True(reader.GetExcelDataType(0) == ExcelDataType.Numeric);
		// but holds a bad value, can't be parsed as a double
		Assert.Throws<FormatException>(() => reader.GetDouble(0));

		// we also can't access it as a string.h
		Assert.Throws<FormatException>(() => reader.GetString(0));
		
		Assert.Equal(0.0000015, reader.GetDouble(1));

		// but when accessed as a string, we get a normalized string
		Assert.Equal("1.5E-06",  reader.GetString(1));
	}

	[Fact]
	public void Date1904True()
	{
		// LibreOffice writes date1904="true" where Excel writes "1"
		using var ms = new MemoryStream();
		using (var fs = File.OpenRead("Data/Date1904.xlsx"))
		{
			fs.CopyTo(ms);
		}
		using (var zip = new ZipArchive(ms, ZipArchiveMode.Update, true))
		{
			var entry = zip.GetEntry("xl/workbook.xml");
			string xml;
			using (var r = new StreamReader(entry.Open()))
			{
				xml = r.ReadToEnd();
			}
			Assert.Contains("date1904=\"1\"", xml);
			entry.Delete();
			using var w = new StreamWriter(zip.CreateEntry("xl/workbook.xml").Open());
			w.Write(xml.Replace("date1904=\"1\"", "date1904=\"true\""));
		}
		ms.Seek(0, SeekOrigin.Begin);

		using var edr = ExcelDataReader.Create(ms, ExcelWorkbookType.ExcelXml);
		for (int i = 0; i < 11; i++)
		{
			Assert.True(edr.Read());
		}
		Assert.Equal(45678d, edr.GetDouble(0));
		Assert.Equal(new DateTime(2029, 1, 22), edr.GetDateTime(0));
	}

	// A number in a cell that names its format by id only.
	static ExcelDataReader NumberWithFormatId(int numFmtId, string value, IExcelSchemaProvider schema)
	{
		var sheet =
			"<worksheet><sheetData><row r='1'><c r='A1' s='1'><v>" + value + "</v></c></row></sheetData></worksheet>";
		var style =
			"<styleSheet xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>" +
			"<cellXfs><xf numFmtId='0'/><xf numFmtId='" + numFmtId + "'/></cellXfs></styleSheet>";
		return XlsxBuilder.Create(sheet, null, style, o => o.Schema = schema);
	}

	[Theory]
	[InlineData(27)]
	[InlineData(28)]
	[InlineData(29)]
	[InlineData(30)]
	[InlineData(31)]
	[InlineData(36)]
	[InlineData(50)]
	[InlineData(51)]
	[InlineData(54)]
	[InlineData(57)]
	[InlineData(58)]
	public void LanguageDateFormat(int numFmtId)
	{
		// Chinese, Japanese and Korean Excel save these date formats without a numFmt element.
		using var r = NumberWithFormatId(numFmtId, "45000", ExcelSchema.NoHeaders);
		Assert.True(r.Read());
		Assert.Equal(FormatKind.Date, r.GetFormat(0)?.Kind);
		Assert.Equal("2023-03-15", r.GetString(0));
	}

	[Theory]
	[InlineData(27)]
	[InlineData(31)]
	[InlineData(58)]
	public void LanguageDateFormatDynamic(int numFmtId)
	{
		using var r = NumberWithFormatId(numFmtId, "45000.25", ExcelSchema.DynamicNoHeaders);
		Assert.True(r.Read());
		Assert.Equal(new DateTime(2023, 3, 15, 6, 0, 0), r.GetValue(0));
	}

	[Theory]
	[InlineData(32)]
	[InlineData(33)]
	public void LanguageTimeFormat(int numFmtId)
	{
		using var r = NumberWithFormatId(numFmtId, "0.75", ExcelSchema.DynamicNoHeaders);
		Assert.True(r.Read());
		Assert.Equal(FormatKind.Time, r.GetFormat(0)?.Kind);
		Assert.Equal("18:00:00", r.GetString(0));
		Assert.Equal(TimeSpan.FromHours(18), r.GetTimeSpan(0));
		Assert.Equal(TimeSpan.FromHours(18), r.GetValue(0));
	}
}
