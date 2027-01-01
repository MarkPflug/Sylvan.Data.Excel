using Sylvan.Testing;
using System;
using System.Data;
using System.Data.Common;
using System.IO;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using Xunit;

namespace Sylvan.Data.Excel;

// the tests defined here will be run against .xls, .xlsx, and .xlsb file
// containing the same content. The expectation is the behavior of the three
// implementations is the same, so the same test code can validate the 
// behavior of the three formats.
public partial class XlsxTests
{
	public virtual ExcelWorkbookType WorkbookType => ExcelWorkbookType.ExcelXml;

	private protected virtual string FileExtension => ".xlsx";

	protected string GetFile([CallerMemberName] string name = "")
	{
		var file = "Data/" + name + FileExtension;
		Assert.True(File.Exists(file), "Test data file " + file + " does not exist or could not be opened.");
		return file;
	}

	ExcelDataReaderOptions noHeaders =
		new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders
		};

	public XlsxTests()
	{
#if NET6_0_OR_GREATER
		Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
#endif
	}

	[Fact]
	public void Big()
	{
		var file = GetFile();

		using var edr = ExcelDataReader.Create(file, noHeaders);
		for (int i = 0; i < 32; i++)
		{
			Assert.True(edr.Read(), "Row " + i);
			Assert.Equal(i + 1, edr.GetInt32(0));

			for (int j = 1; j < edr.FieldCount; j++)
			{
				Assert.Equal(j + 1, edr.GetInt32(j));
			}
		}
		Assert.False(edr.Read());
	}

	// Regression test for a formula whose cached result is a string, where the formula is also
	// the base/anchor cell of a shared formula group. In BIFF8 (.xls) this means an Array/SharedFmla/
	// DataTable record intervenes between the Formula record and its String record.
	[Fact]
	public void SharedFormulaString()
	{
		var file = GetFile();

		using var edr = ExcelDataReader.Create(file, noHeaders);
		for (int i = 0; i < 7; i++)
		{
			Assert.True(edr.Read(), "Row " + i);
			Assert.Equal(i, edr.GetInt32(0));
			Assert.Equal("Item " + i, edr.GetString(1));
			Assert.Equal(100 + i, edr.GetInt32(2));
			Assert.Equal((i % 2) == 1, edr.GetBoolean(3));

			// the formula returns an empty string which we interpret as null.
			Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(4));			
			Assert.Equal(4, edr.RowFieldCount);
			Assert.Equal("", edr.GetString(4));

			Assert.True(edr.IsDBNull(4));
		}
		Assert.False(edr.Read());
	}

	static readonly string[] ColumnHeaders = new[]
	{
		"Id", "Name", "Date", "Amount", "Code", "Flagged", "Lat", "Lon"
	};

	[Fact]
	public void Headers()
	{
		var file = GetFile("Schema");
		using var r = ExcelDataReader.Create(file);

		for (int i = 0; i < r.FieldCount; i++)
		{
			Assert.Equal(ColumnHeaders[i], r.GetName(i));
		}
	}

	[Fact]
	public void HeadersWithSchema()
	{
		var file = GetFile("Schema");
		var schema = new ExcelSchema(true, GetSchema());
		using var r = ExcelDataReader.Create(file, new ExcelDataReaderOptions { Schema = schema });

		for (int i = 0; i < r.FieldCount; i++)
		{
			Assert.Equal(ColumnHeaders[i], r.GetName(i));
		}
	}

	[Fact]
	public void Numbers()
	{
		var file = GetFile();
		using var r = ExcelDataReader.Create(file, noHeaders);
		r.Read();
		Assert.Equal("3.3", r.GetString(0));
		Assert.Equal(3.3, r.GetDouble(0));
		Assert.Equal(3.3m, r.GetDecimal(0));
		Assert.Equal("1E+77", r.GetString(1));
		Assert.Equal(1E+77, r.GetDouble(1));
		Assert.Throws<InvalidCastException>(() => r.GetDecimal(1));
		Assert.Equal("3.33", r.GetString(2));
		Assert.Equal(3.33, r.GetDouble(2));
		Assert.Equal(3.33m, r.GetDecimal(2));
		Assert.Equal("3.333", r.GetString(3));
		Assert.Equal(3.333, r.GetDouble(3));
		Assert.Equal(3.333m, r.GetDecimal(3));
		Assert.Equal("3.3333", r.GetString(4));
		Assert.Equal(3.3333, r.GetDouble(4));
		Assert.Equal(3.3333m, r.GetDecimal(4));
		Assert.Equal("-9303.83", r.GetString(5));
		Assert.Equal(-9303.83, r.GetDouble(5));
		Assert.Equal(-9303.83m, r.GetDecimal(5));
		Assert.False(r.Read());
	}

	[Fact]
	public void DateTime()
	{
		var file = GetFile();

		var epoch = new DateTime(1900, 1, 1);
		using var edr = ExcelDataReader.Create(file);
		for (int i = 0; i < 22; i++)
		{
			Assert.True(edr.Read());
			var value = edr.GetDouble(0);
			var vs = value.ToString("G15");
			Assert.Equal(i / 10d, value);
			var v = edr.GetDouble(1);
			Assert.Equal(vs, v.ToString("G15"));
			v = edr.GetDouble(2);
			Assert.Equal(vs, v.ToString("G15"));
			v = edr.GetDouble(3);
			Assert.Equal(vs, v.ToString("G15"));

			if (i < 10)
			{
				var s = edr.GetString(1);
				Assert.Equal("", s);
				Assert.Throws<InvalidCastException>(() => edr.GetDateTime(1));
				Assert.Throws<InvalidCastException>(() => edr.GetDateTime(2));
				Assert.Equal(System.DateTime.MinValue.AddMinutes(i * 144), edr.GetDateTime(3));
			}
			else
			{
				var dayTicks = value * TimeSpan.TicksPerDay;
				var ticks = (long)dayTicks - TimeSpan.TicksPerDay;
				var dt = epoch.AddTicks(ticks);

				var dt1 = edr.GetDateTime(1);
				Assert.Equal(dt, dt1);
				var dt2 = edr.GetDateTime(2);
				Assert.Equal(dt, dt2);
				var dt3 = edr.GetDateTime(3);
				Assert.Equal(dt, dt3);
			}
		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void Format()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file, noHeaders);
		int row = 0;
		ExcelFormat fmt;
		for (int i = 0; i < 20; i++)
		{
			Assert.True(edr.Read());
			Assert.Equal(i + 1, edr.GetInt32(0));
			fmt = edr.GetFormat(1);
			if (!edr.IsDBNull(1))
				Assert.Equal(FormatKind.Number, fmt.Kind);
			fmt = edr.GetFormat(2);
			if (!edr.IsDBNull(2))
				Assert.Equal(FormatKind.Date, fmt.Kind);
			fmt = edr.GetFormat(3);
			if (!edr.IsDBNull(3))
				Assert.Equal(FormatKind.Time, fmt.Kind);
			row++;
		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void Gap()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file, noHeaders);
		for (int i = 0; i < 41; i++)
		{
			Assert.True(edr.Read());

			var str = edr.GetString(0);
			if (i % 10 == 0)
			{
				Assert.Equal("" + ((char)('a' + i / 10)), str);
			}
			else
			{
				Assert.True(edr.IsDBNull(0));
				Assert.Equal("", str);
			}
		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void GapRowFieldCount()
	{
		var file = GetFile("Gap");
		using var edr = ExcelDataReader.Create(file, noHeaders);
		for (int i = 0; i < 41; i++)
		{
			Assert.True(edr.Read());

			if (i % 10 == 0)
			{
				Assert.Equal(1, edr.RowFieldCount);
			}
			else
			{
				Assert.Equal(0, edr.RowFieldCount);
			}
		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void MultiSheet()
	{
		var opts = new ExcelDataReaderOptions { FormulaErrorHandling = FormulaErrorHandling.Null };
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.Equal(2, edr.WorksheetCount);
		Assert.Equal("Primary", edr.WorksheetName);
		Assert.True(edr.NextResult());
		Assert.Equal("Secondary", edr.WorksheetName);
		Assert.False(edr.NextResult());
		Assert.Null(edr.WorksheetName);
	}

	Schema GetSchema(string name = "Schema")
	{
		var schemaText = File.ReadAllText("Data/" + name + ".txt");
		var schema = Data.Schema.Parse(schemaText);
		return schema;
	}

	[Fact]
	public void Func()
	{
		var opts =
			new ExcelDataReaderOptions
			{
				FormulaErrorHandling = FormulaErrorHandling.Null,
				Schema = ExcelSchema.NoHeaders
			};

		var file = GetFile();

		using var edr = ExcelDataReader.Create(file, opts);
		Assert.Equal(3, edr.FieldCount);

		Assert.True(edr.Read()); // 1
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(0, edr.GetDouble(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.Error, edr.GetExcelDataType(2));
		Assert.Equal(ExcelErrorCode.DivideByZero, edr.GetFormulaError(2));
		var ex = Assert.Throws<ExcelFormulaException>(() => edr.GetDouble(2));
		Assert.Equal(ExcelErrorCode.DivideByZero, ex.ErrorCode);

		Assert.True(edr.Read()); // 2
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(1, edr.GetDouble(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.False(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(2));
		Assert.Equal(2, edr.GetDouble(2));

		Assert.True(edr.Read()); // 3
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(2, edr.GetDouble(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(2));
		Assert.Equal(1.5, edr.GetDouble(2));

		Assert.True(edr.Read()); // 4
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(3, edr.GetDouble(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.False(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(2));
		Assert.Equal(2, edr.GetDouble(2));

		Assert.True(edr.Read()); // 5
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(6, edr.GetDouble(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.Error, edr.GetExcelDataType(2));
		ex = Assert.Throws<ExcelFormulaException>(() => edr.GetDouble(2));
		Assert.Equal(ExcelErrorCode.Value, ex.ErrorCode);

		Assert.True(edr.Read()); // 6
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(0));
		Assert.Equal("a", edr.GetString(0));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(1));
		Assert.Equal("b", edr.GetString(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.Equal("ab", edr.GetString(2));

		Assert.False(edr.Read());
	}

	[Fact]
	public void Error()
	{
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };

		var file = GetFile("Func");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		Assert.Throws<ExcelFormulaException>(() => edr.GetString(2));
	}

	[Fact]
	public void ErrorAsNull()
	{
		var opts = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders,
			FormulaErrorHandling = FormulaErrorHandling.Null
		};

		var file = GetFile("Func");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		Assert.True(edr.IsDBNull(2));
		//Assert.True(edr.IsDBNullAsync(2));
		Assert.Equal("", edr.GetString(2));
	}

	// This represents the errors as they appear in the FormulaError.xls* files.
	static ExcelErrorCode[] FormulaErrorCodes =
		[
			ExcelErrorCode.DivideByZero,
			ExcelErrorCode.Value,
			ExcelErrorCode.Name,
			ExcelErrorCode.Number,
			ExcelErrorCode.NotAvailable,
			ExcelErrorCode.Null,
			// These are newer errors that appear differently in newer
			// versions of Excel, but appear a "Value" errors
			// in the file.
			ExcelErrorCode.Value, // #SPILL!
			ExcelErrorCode.Value, // #CALC!
		];

	[Fact]
	public void FormulaError()
	{
		var opts = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders,
		};

		var file = GetFile();
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		ExcelFormulaException e;

		e = Assert.Throws<ExcelFormulaException>(() => edr.GetString(6));

		for (int i = 0; i < FormulaErrorCodes.Length; i++)
		{
			var code = FormulaErrorCodes[i];
			e = Assert.Throws<ExcelFormulaException>(() => edr.GetString(i));
			Assert.Equal(code, e.ErrorCode);
			Assert.Equal(code, edr.GetFormulaError(i));
		}

	}

	[Fact]
	public void FormulaErrorAsString()
	{
		var opts = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders,
			FormulaErrorHandling = FormulaErrorHandling.String
		};

		var file = GetFile("FormulaError");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());


		for (int i = 0; i < FormulaErrorCodes.Length; i++)
		{
			var code = FormulaErrorCodes[i];
			Assert.Equal(ExcelError.GetErrorString(code), edr.GetString(i));
			Assert.Equal(ExcelDataType.Error, edr.GetExcelDataType(i));
			Assert.Equal(code, edr.GetFormulaError(i));
		}
	}

	[Fact]
	public void FormulaErrorAsNull()
	{
		var opts = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders,
			FormulaErrorHandling = FormulaErrorHandling.Null
		};

		var file = GetFile("FormulaError");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());

		for (int i = 0; i < FormulaErrorCodes.Length; i++)
		{
			var code = FormulaErrorCodes[i];
			// error cells will be seen as null/empty
			Assert.True(edr.IsDBNull(i));
			Assert.Equal("", edr.GetString(i));
			// but also expose the fact that they are, indeed, an error
			Assert.Equal(ExcelDataType.Error, edr.GetExcelDataType(i));
			Assert.Equal(code, edr.GetFormulaError(i));
		}
	}

	class NonNullSchema : IExcelSchemaProvider
	{
		bool hasHeaders;

		class Col : DbColumn
		{
			public Col(string name, int ordinal)
			{
				this.ColumnName = name;
				this.ColumnOrdinal = ordinal;
				this.AllowDBNull = false;
				this.DataType = typeof(string);
			}
		}

		public NonNullSchema(bool hasHeaders = false)
		{
			this.hasHeaders = hasHeaders;
		}

		public DbColumn GetColumn(string sheetName, string name, int ordinal)
		{
			return new Col(name, ordinal);
		}

		public bool HasHeaders(string sheetName)
		{
			return hasHeaders;
		}

		public int GetFieldCount(ExcelDataReader reader)
		{
			return reader.RowFieldCount;
		}
	}

	[Fact]
	public void ErrorAsEmptyString()
	{
		var opts = new ExcelDataReaderOptions
		{
			Schema = new NonNullSchema(),
			FormulaErrorHandling = FormulaErrorHandling.Null
		};

		var file = GetFile("Func");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		Assert.False(edr.IsDBNull(2));
		Assert.Equal("", edr.GetString(2));
	}

	[Fact]
	public void GetValueTest()
	{
		var file = GetFile("Schema");

		using var edr = ExcelDataReader.Create(file);
		while (edr.Read())
		{
			for (int i = 0; i < edr.FieldCount; i++)
			{
				var value = edr.GetValue(i);
				Assert.True(value is string);
			}
		}
	}

	[Fact]
	public void GetValueWithSchemaTest()
	{
		var schema = GetSchema();
		var opts = new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) };
		var file = GetFile("Schema");
		using var edr = ExcelDataReader.Create(file, opts);
		var cols = schema.GetColumnSchema();
		while (edr.Read())
		{
			for (int i = 0; i < edr.FieldCount; i++)
			{
				var value = edr.GetValue(i);

				Assert.IsType(cols[i].DataType, value);
			}
		}
	}

	[Fact]
	public void Schema()
	{
		var schema = GetSchema();
		var opts = new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) };
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.Equal(typeof(int), edr.GetFieldType(0));
		Assert.Equal(typeof(string), edr.GetFieldType(1));
		Assert.Equal(typeof(DateTime), edr.GetFieldType(2));
		Assert.Equal(typeof(decimal), edr.GetFieldType(3));
		Assert.Equal(typeof(string), edr.GetFieldType(4));
		Assert.Equal(typeof(bool), edr.GetFieldType(5));
		Assert.Equal(typeof(double), edr.GetFieldType(6));
		Assert.Equal(typeof(double), edr.GetFieldType(7));

		var colSchema = edr.GetColumnSchema();
		for (int i = 0; i < colSchema.Count; i++)
		{
			Assert.Equal(colSchema[i].DataType, edr.GetFieldType(i));
		}

		var names = new[] { "James", "Janet", "Frank", "Laura" };
		var dates = new[] {
				new DateTime(2020, 1, 1),
				new DateTime(2022, 1, 1),
				new DateTime(2021, 1, 1),
				new DateTime(2019, 1, 1),
			};

		for (int i = 0; i < 4; i++)
		{
			Assert.True(edr.Read());
			Assert.Equal(i + 1, edr.GetInt32(0));
			Assert.Equal(i + 1, edr.GetInt16(0));
			Assert.Equal(i + 1, edr.GetValue(0));
			Assert.Equal("" + (i + 1), edr.GetString(0));
			Assert.Equal(names[i], edr.GetString(1));

			Assert.Equal(dates[i], edr.GetDateTime(2));

			Assert.Equal(i >= 2, edr.GetBoolean(5));
			Assert.Equal((i >= 2).ToString(), edr.GetString(5));

			var a = edr.GetDouble(3);
			var b = edr.GetDecimal(3);
			Assert.Equal(a, (double)b);

			a = edr.GetDouble(6);
			b = edr.GetDecimal(6);
			Assert.Equal(a, (double)b);

			a = edr.GetDouble(7);
			b = edr.GetDecimal(7);
			Assert.Equal(a, (double)b);

		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void GetSchemaTable()
	{
		var schema = GetSchema();
		var opts = new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) };
		var file = GetFile("Schema");
		using var edr = ExcelDataReader.Create(file, opts);
		var st = edr.GetSchemaTable();
		Assert.Equal(8, st.Rows.Count);
	}

	[Fact]
	public void DataTable()
	{
		var schema = GetSchema();
		var opts = new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) };
		var file = GetFile("Schema");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.Equal(1, edr.RowNumber);
		var dt = new DataTable();
		dt.Load(edr);

		var cols = dt.Columns;
		Assert.Equal(typeof(int), cols[0].DataType);
		Assert.Equal(typeof(string), cols[1].DataType);
		Assert.Equal(typeof(DateTime), cols[2].DataType);
		Assert.Equal(typeof(decimal), cols[3].DataType);
		Assert.Equal(typeof(string), cols[4].DataType);
		Assert.Equal(typeof(bool), cols[5].DataType);
		Assert.Equal(typeof(double), cols[6].DataType);
		Assert.Equal(typeof(double), cols[7].DataType);

		Assert.Equal(4, dt.Rows.Count);
	}

	[Fact]
	public void Jagged()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);

		Assert.Equal(3, edr.FieldCount);
		Assert.True(edr.Read());
		Assert.Equal(3, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(2, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(1, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(3, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(4, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(5, edr.RowFieldCount);
		Assert.False(edr.Read());
	}

	[Fact]
	public void SkipRowsBasic()
	{
		var file = GetFile("SkipHeaders");
		using var edr = ExcelDataReader.Create(file);

		Assert.True(edr.TryOpenWorksheet("Annual Report 2022"));

		// look for the row containing headers.
		while (edr.Read())
		{
			if (edr.GetString(0) == "CustomerId")
			{
				break;
			}
		}

		// initialize the sheet using the first row of data.
		edr.Initialize();

		var table = new DataTable();
		table.Load(edr);

		Assert.Equal(12, table.Rows.Count);
		Assert.Equal(6, table.Columns.Count);

		Assert.Equal(typeof(string), table.Columns[0].DataType);
		Assert.Equal(typeof(string), table.Columns[3].DataType);
	}

	[Fact]
	public void SkipRowsNoHeadersNoSchema()
	{
		// tests when data doesn't start on the first row
		// and there are no headers. The file used does have a header row
		// but it is skipped over.

		var file = GetFile("SkipHeaders");
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.True(edr.TryOpenWorksheet("Annual Report 2022"));

		// look for the row containing headers.
		while (edr.Read())
		{
			if (edr.GetString(0) == "CustomerId")
			{
				break;
			}
		}

		edr.Read();// skip over the row containing headers.

		// initialize the sheet using the first row of data.
		edr.Initialize();

		var table = new DataTable();
		table.Load(edr);

		Assert.Equal(12, table.Rows.Count);
		// the 6th column is not seen here, because it has no header
		Assert.Equal(5, table.Columns.Count);

		Assert.Equal(typeof(string), table.Columns[0].DataType);
		Assert.Equal(typeof(string), table.Columns[3].DataType);
	}

	[Fact]
	public void SkipRowsSchema()
	{
		var file = GetFile("SkipHeaders");
		var schema = Data.Schema.Parse(":int,,:decimal?,:date?,:boolean,");
		var opts = new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) };
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.Equal(1, edr.RowNumber);

		edr.TryOpenWorksheet("Annual Report 2022");

		Assert.Equal(1, edr.RowNumber);
		// look for the row containing headers.
		while (edr.Read())
		{
			if (edr.GetString(0) == "CustomerId")
			{
				break;
			}
		}

		Assert.Equal(4, edr.RowNumber);

		// set the column schema
		edr.Initialize();

		var table = new DataTable();

		table.Load(edr);

		Assert.Equal(12, table.Rows.Count);
		Assert.Equal(6, table.Columns.Count);

		Assert.Equal(typeof(int), table.Columns[0].DataType);
		Assert.Equal(typeof(DateTime), table.Columns[3].DataType);
	}

	[Fact]
	public void Hidden()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);

		Assert.Equal("Sheet1", edr.WorksheetName);
		Assert.True(edr.NextResult());
		Assert.Equal("Sheet3", edr.WorksheetName);
		Assert.False(edr.NextResult());
	}

	[Fact]
	public void HiddenEnabled()
	{
		var file = GetFile("Hidden");
		var opts = new ExcelDataReaderOptions { ReadHiddenWorksheets = true };
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.Equal("Sheet1", edr.WorksheetName);
		Assert.True(edr.NextResult());
		Assert.Equal("Hidden", edr.WorksheetName);
		Assert.True(edr.NextResult());
		Assert.Equal("Sheet3", edr.WorksheetName);
		Assert.False(edr.NextResult());
	}

	[Fact]
	public void CustomFormat()
	{
		var file = GetFile();
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };

		using var edr = ExcelDataReader.Create(file, opts);

		while (edr.Read())
		{
			// implied assertion that this doesn't throw.
			var str = edr.GetString(0);
		}
	}

	[Fact]
	public void FieldAccessTests()
	{
		var file = GetFile("Jagged");
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, opts);
		while (edr.Read())
		{
			int i;
			for (i = 0; i < edr.FieldCount; i++)
			{
				Assert.Equal(typeof(string), edr.GetFieldType(i));
			}

			// any extra columns in the row don't have a schema
			// and GetFieldType should be object.
			for (i = edr.FieldCount; i < edr.RowFieldCount; i++)
			{
				Assert.Equal(typeof(object), edr.GetFieldType(i));
			}

			var end = Math.Max(edr.RowFieldCount, edr.FieldCount);
			for (i = end; i < 20; i++)
			{
				Assert.Equal(typeof(object), edr.GetFieldType(i));
				Assert.True(edr.IsDBNull(i));
				Assert.Equal(DBNull.Value, edr.GetValue(i));
				Assert.Equal(string.Empty, edr.GetString(i));
				Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(i));
				Assert.Equal(DBNull.Value, edr.GetExcelValue(i));
			}

			i = edr.MaxFieldCount - 1;

			Assert.Equal(typeof(object), edr.GetFieldType(i));
			Assert.True(edr.IsDBNull(i));
			Assert.Equal(DBNull.Value, edr.GetValue(i));
			Assert.Equal(string.Empty, edr.GetString(i));
			Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(i));
			Assert.Equal(DBNull.Value, edr.GetExcelValue(i));

			i = edr.MaxFieldCount;
			Assert.Throws<ArgumentOutOfRangeException>(() => edr.GetFieldType(i));
			Assert.Throws<ArgumentOutOfRangeException>(() => edr.GetValue(i));
			Assert.Throws<ArgumentOutOfRangeException>(() => edr.GetString(i));
			Assert.Throws<ArgumentOutOfRangeException>(() => edr.GetExcelDataType(i));
			Assert.Throws<ArgumentOutOfRangeException>(() => edr.GetExcelValue(i));
		}
	}

	[Fact(Skip = "This test causes problems with other tests using the Numbers file.")]
	public void Dispose()
	{
		var file = GetFile("Numbers");
		using (var edr = ExcelDataReader.Create(file))
		{

			while (edr.Read())
			{
				// implied assertion that this doesn't throw.
				var str = edr.GetString(0);
			}
		}
		// implied assertion that we are able to open the file, indicating that it was properly disposed.
		// TODO: we can't exclusively lock this file here, because other concurrent tests might need to read it.
		var s = File.Open(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
		s.Dispose();
	}

	[Fact]
	public void DisposeUnowned()
	{
		// when created with a stream, disposing the reader
		// doesn't close the stream.
		var file = GetFile("Numbers");
		using var fs = File.OpenRead(file);
		using var stream = new TestStream(fs);
		using (var edr = ExcelDataReader.Create(stream, WorkbookType))
		{
			while (edr.Read())
			{
				// implied assertion that this doesn't throw.
				var str = edr.GetString(0);
			}
		}
		Assert.False(stream.IsClosed);
	}

	[Fact]
	public void NonAscii()
	{
		var file = this.GetFile("NonAscii");
		using var edr = ExcelDataReader.Create(file, this.noHeaders);
		Assert.True(edr.Read());
		var actual = edr.GetString(0);
		Assert.Equal("Axéréal", actual);
	}

	[Fact]
	public void Blank2ndSheet()
	{
		var file = this.GetFile();

		var sheetNumber = 1;

		using var edr = ExcelDataReader.Create(file, this.noHeaders);
		do
		{
			if (sheetNumber == 2)
			{
				Assert.False(edr.Read());
			}
			else
			{
				while (edr.Read())
				{
					;
				}
			}
			sheetNumber++;

		} while (edr.NextResult());
	}

	[Fact]
	public void GetNameOutOfBounds()
	{
		var file = this.GetFile("Schema");

		using var edr = ExcelDataReader.Create(file);
		int i = 0;
		string header;
		for (; i < edr.FieldCount; i++)
		{
			header = edr.GetName(i);
			Assert.NotNull(header);
			Assert.NotEqual("", header);
		}

		header = edr.GetName(i);
		Assert.NotNull(header);
		Assert.Equal(string.Empty, header);
	}

	[Fact]
	public void Merge()
	{
		var file = this.GetFile();
		using var edr = ExcelDataReader.Create(file, new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders });
		Assert.Equal(3, edr.RowCount);
		Assert.True(edr.Read());
		Assert.Equal("a", edr.GetString(0));
		Assert.Equal("2", edr.GetString(3));
		Assert.Equal("3", edr.GetString(4));
		Assert.True(edr.Read());
		Assert.Equal("b", edr.GetString(0));
		Assert.Equal("c", edr.GetString(1));
		Assert.Equal("4", edr.GetString(3));
		Assert.Equal("5", edr.GetString(4));
		Assert.True(edr.Read());
		Assert.Equal("6", edr.GetString(3));
		Assert.Equal("7", edr.GetString(4));
		Assert.False(edr.Read());
	}

	[Fact]
	public void Bool()
	{
		var opts = new ExcelDataReaderOptions
		{
			TrueString = "Yes",
		};
		var file = this.GetFile();
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		Assert.True(edr.GetBoolean(0));
		Assert.True(edr.GetBoolean(1));
		Assert.True(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.False(edr.GetBoolean(0));
		Assert.False(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.True(edr.GetBoolean(0));
		Assert.True(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.False(edr.GetBoolean(0));
		Assert.False(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
	}

	[Fact]
	public void Boolean()
	{
		var file = this.GetFile();
		using var edr = ExcelDataReader.Create(file);

		Assert.True(edr.Read());

		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.False(edr.IsDBNull(0));
		Assert.True(edr.GetBoolean(0));

		Assert.Equal("True", edr.GetValue(0)); // without a schema, this is a string

		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.False(edr.IsDBNull(1));
		Assert.Equal("True", edr.GetValue(1));

		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.True(edr.GetBoolean(2));
		Assert.False(edr.IsDBNull(2));
		Assert.Equal("true", edr.GetValue(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.False(edr.GetBoolean(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.False(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.False(edr.GetBoolean(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(0));
		Assert.Equal(DBNull.Value, edr.GetValue(0));
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(1));
		Assert.Equal(DBNull.Value, edr.GetValue(1));
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(2));
		Assert.Equal(DBNull.Value, edr.GetValue(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.True(edr.GetBoolean(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.True(edr.GetBoolean(2));
	}

	[Fact]
	public void BooleanSchema()
	{
		var file = this.GetFile("Boolean");

		var schema =
			new Schema.Builder()
			.Add<bool?>("Boolean")
			.Add<bool?>("Formula")
			.Add<bool?>("String")
			.Build();

		using var edr = ExcelDataReader.Create(file, new ExcelDataReaderOptions { Schema = new ExcelSchema(true, schema) });

		Assert.True(edr.Read());

		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.False(edr.IsDBNull(0));
		Assert.True(edr.GetBoolean(0));
		Assert.Equal(true, edr.GetValue(0)); // with the schema this is a boolean

		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.False(edr.IsDBNull(1));
		Assert.Equal(true, edr.GetValue(1));

		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.True(edr.GetBoolean(2));
		Assert.False(edr.IsDBNull(2));
		Assert.Equal(true, edr.GetValue(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.False(edr.GetBoolean(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.False(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.False(edr.GetBoolean(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(0));
		Assert.Equal(typeof(bool), edr.GetFieldType(0)); // still boolean type, even though this cell is null
		Assert.Equal(DBNull.Value, edr.GetValue(0));
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(1));
		Assert.Equal(DBNull.Value, edr.GetValue(1));
		Assert.Equal(ExcelDataType.Null, edr.GetExcelDataType(2));
		Assert.Equal(DBNull.Value, edr.GetValue(2));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
		Assert.True(edr.GetBoolean(0));
		Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(1));
		Assert.True(edr.GetBoolean(1));
		Assert.Equal(ExcelDataType.String, edr.GetExcelDataType(2));
		Assert.True(edr.GetBoolean(2));
	}

	[Fact]
	public void BoolSchema()
	{
		var schemaSpec = ":bool{Yes|No},:bool,:bool{Yes|},:bool{|0}";
		var schema = Sylvan.Data.Schema.Parse(schemaSpec);
		var opts = new ExcelDataReaderOptions
		{
			Schema = new ExcelSchema(true, schema)
		};

		var file = this.GetFile("Bool");
		using var edr = ExcelDataReader.Create(file, opts);
		Assert.True(edr.Read());
		Assert.True(edr.GetBoolean(0));
		Assert.True(edr.GetBoolean(1));
		Assert.True(edr.GetBoolean(2));
		Assert.True(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.False(edr.GetBoolean(0));
		Assert.False(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.True(edr.GetBoolean(0));
		Assert.True(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.True(edr.GetBoolean(3));
		Assert.True(edr.Read());
		Assert.False(edr.GetBoolean(0));
		Assert.False(edr.GetBoolean(1));
		Assert.False(edr.GetBoolean(2));
		Assert.False(edr.GetBoolean(3));
	}

	[Fact]
	public void GetOrdinal()
	{
		var reader = ExcelDataReader.Create(GetFile("Bool"));
		Assert.Equal(0, reader.GetOrdinal("string"));
		Assert.Equal(0, reader.GetOrdinal("sTrInG"));
		Assert.Equal(3, reader.GetOrdinal("stringnum"));
		Assert.Equal(3, reader.GetOrdinal("STRINGNUM"));
	}

	[Fact]
	public void OpenWorksheetFound()
	{
		var reader = ExcelDataReader.Create(GetFile("MultiSheet"));
		Assert.True(reader.TryOpenWorksheet("Secondary"));
		Assert.True(reader.Read());
		Assert.Equal("e", reader.GetString(0));
	}

	[Fact]
	public void OpenWorksheetMissing()
	{
		var reader = ExcelDataReader.Create(GetFile("MultiSheet"));
		Assert.False(reader.TryOpenWorksheet("MISSING"));
		// we're still on the original sheet.
		Assert.True(reader.Read());
		Assert.Equal("b", reader.GetString(0));
	}

	[Fact]
	public void OpenWorksheetBacktrack()
	{
		var reader = ExcelDataReader.Create(GetFile("MultiSheet"));
		Assert.True(reader.NextResult());
		Assert.Equal("Secondary", reader.WorksheetName);
		Assert.True(reader.Read());
		Assert.Equal("e", reader.GetString(0));
		Assert.True(reader.TryOpenWorksheet("Primary"));
		Assert.Equal("Primary", reader.WorksheetName);
		Assert.True(reader.Read());
		Assert.Equal("b", reader.GetString(0));
		Assert.True(reader.NextResult());
		Assert.Equal("Secondary", reader.WorksheetName);
	}

	enum MyEnum
	{
		Yes = 1,
		Some,
		Maybe,
		None,
	}

	[Fact]
	public void Enum()
	{
		var reader = ExcelDataReader.Create(GetFile("Bool"));
		Assert.True(reader.Read());
		Assert.Equal(MyEnum.Yes, reader.GetFieldValue<MyEnum>(2));
		Assert.True(reader.Read());
		Assert.Equal(MyEnum.Some, reader.GetFieldValue<MyEnum>(2));
		Assert.True(reader.Read());
		Assert.Equal(MyEnum.Maybe, reader.GetFieldValue<MyEnum>(2));
		Assert.True(reader.Read());
		Assert.Equal(MyEnum.None, reader.GetFieldValue<MyEnum>(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void GetFieldValue()
	{
		using var reader = ExcelDataReader.Create(GetFile("Schema"));
		Assert.True(reader.Read());
		Assert.Equal(1, reader.GetFieldValue<int>(0));
		Assert.Equal("James", reader.GetFieldValue<string>(1));
		Assert.Equal(new DateTime(2020, 1, 1), reader.GetFieldValue<DateTime>(2));
		Assert.Equal(1234.56m, reader.GetFieldValue<decimal>(3));
		Assert.Equal('A', reader.GetFieldValue<char>(4));
		Assert.False(reader.GetFieldValue<bool>(5));
		Assert.Equal(45.65452, reader.GetFieldValue<double>(6));
	}

	[Fact]
	public void Init()
	{
		using var reader = ExcelDataReader.Create(GetFile());
		Assert.Equal(3, reader.FieldCount);
		Assert.Equal("a", reader.GetName(0));
		Assert.Equal("b", reader.GetName(1));
		Assert.Equal("c", reader.GetName(2));
		// calling Initialize shouldn't change anything if Read hasn't been called.
		reader.Initialize();
		Assert.Equal(3, reader.FieldCount);
		Assert.Equal("a", reader.GetName(0));
		Assert.Equal("b", reader.GetName(1));
		Assert.Equal("c", reader.GetName(2));
		Assert.True(reader.Read());
		Assert.Equal(1, reader.GetInt32(0));
		Assert.True(reader.IsDBNull(1));
		Assert.Equal(string.Empty, reader.GetString(1));
		Assert.True(reader.Read());
		Assert.Equal(1, reader.GetInt32(0));
		Assert.Equal(2, reader.GetInt32(1));
		Assert.Equal(3, reader.GetInt32(2));
		Assert.False(reader.Read());
	}

	[Fact]
	public void SchemaColumnRename()
	{
		var file = GetFile("Schema");
		var s = Data.Schema.Parse("Name>Account Name,Date>Account Creation Date,Flagged>Is Flagged for Deletion");
		var schema = new ExcelSchema(true, s);
		var opts = new ExcelDataReaderOptions { Schema = schema };
		var edr = ExcelDataReader.Create(file, opts);
		Assert.Equal(1, edr.GetOrdinal("Account Name"));
		Assert.Equal(2, edr.GetOrdinal("Account Creation Date"));
		Assert.Equal(5, edr.GetOrdinal("Is Flagged for Deletion"));
	}

	[Fact]
	public void BlankFirstRow()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(0, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(4, edr.RowFieldCount);
		Assert.Equal("", edr.GetString(0));
		Assert.Equal("a", edr.GetString(1));
		Assert.Equal("b", edr.GetString(2));
		Assert.Equal("c", edr.GetString(3));
		Assert.True(edr.Read());
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(4, edr.RowFieldCount);
		Assert.Equal("", edr.GetString(0));
		Assert.Equal("1", edr.GetString(1));
		Assert.Equal("2", edr.GetString(2));
		Assert.Equal("3", edr.GetString(3));
		Assert.False(edr.Read());
	}

	[Fact]
	public void BlankFirstRowNoHeader()
	{
		var file = GetFile("BlankFirstRow");
		var o = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, o);

		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(0, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(0, edr.RowFieldCount);
		Assert.True(edr.Read());
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(4, edr.RowFieldCount);
		Assert.Equal("", edr.GetString(0));
		Assert.Equal("a", edr.GetString(1));
		Assert.Equal("b", edr.GetString(2));
		Assert.Equal("c", edr.GetString(3));
		Assert.True(edr.Read());
		Assert.Equal(0, edr.FieldCount);
		Assert.Equal(4, edr.RowFieldCount);
		Assert.Equal("", edr.GetString(0));
		Assert.Equal("1", edr.GetString(1));
		Assert.Equal("2", edr.GetString(2));
		Assert.Equal("3", edr.GetString(3));
		Assert.False(edr.Read());
	}

	[Theory]
	[InlineData("Big")]
	[InlineData("BlankFirstRow")]
	public void RowNumber(string filename)
	{
		var file = GetFile(filename);
		using var edr = ExcelDataReader.Create(file);
		int idx = 0;
		while (edr.Read())
		{
			Assert.Equal(2 + idx, edr.RowNumber);
			idx++;
		}
	}

	[Theory]
	[InlineData("Big")]
	[InlineData("BlankFirstRow")]
	public void RowNumberNoHeader(string filename)
	{
		var file = GetFile(filename);
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, opts);
		int idx = 0;
		while (edr.Read())
		{
			Assert.Equal(1 + idx, edr.RowNumber);
			idx++;
		}
	}

	[Fact]
	public void Whitespace()
	{
		var file = GetFile("WS");
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.True(edr.Read());
		Assert.Equal("a ", edr.GetString(0));
		Assert.Equal(" b", edr.GetString(1));
		Assert.Equal(" c ", edr.GetString(2));
	}

	[Fact]
	public void RichText()
	{
		var file = GetFile();
		var opts = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		using var edr = ExcelDataReader.Create(file, opts);

		Assert.True(edr.Read());
		Assert.Equal("asdf qwer zxcv", edr.GetString(0));
		Assert.False(edr.Read());
	}

	[Fact]
	public void Read()
	{
		var file = GetFile("Schema");
		using var edr = ExcelDataReader.Create(file);
		while (edr.Read()) ;

		Assert.False(edr.Read());
	}

	[Fact]
	public void Date1904()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);
		// Excel doesn't know what to do with negative date values.
		// In some cases, it will display nonsense
		// Excel in 1904 date mode renders negative numerical values
		// as negative dates. So, we'll throw
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1000d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1.5, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-0.5d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		// Positive values, are all very normal, using 1904 as the epoch
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(0, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 1, 1), edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(0.5, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 1, 1, 12, 0, 0), edr.GetDateTime(0));

		// 1900-01-01 is the earliest date that renders correctly.
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(1d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 1, 2), edr.GetDateTime(0));

		// 1904 was a leapyear
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(59d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 2, 29), edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(60d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 3, 1), edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(61d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1904, 3, 2), edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(45678d, edr.GetDouble(0));
		Assert.Equal(new DateTime(2029, 1, 22), edr.GetDateTime(0));
	}

	[Fact]
	public void Date1900()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);
		// Excel doesn't know what to do with negative date values.
		// In some cases, it will display nonsense

		// Excel renders negative values as as string of hash chars '#'
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1000d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1.5, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-1d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(-0.5d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		// The range [0, 1) renders in Excel as 1900-01-00, which is nonsense.
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(0, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(0.5, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		// 1900-01-01 is the earliest date that renders correctly.
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(1d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1900, 1, 1), edr.GetDateTime(0));

		// Also valid.
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(59d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1900, 2, 28), edr.GetDateTime(0));

		// 1900 was not a leapyear, and [60, 61) will render as Feb 29.
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(60d, edr.GetDouble(0));
		Assert.Throws<InvalidCastException>(() => edr.GetDateTime(0));

		// There is essentially a gap day in the logic for the incorrect leapyear
		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(61d, edr.GetDouble(0));
		Assert.Equal(new DateTime(1900, 3, 1), edr.GetDateTime(0));

		Assert.True(edr.Read());
		Assert.Equal(ExcelDataType.Numeric, edr.GetExcelDataType(0));
		Assert.Equal(45678d, edr.GetDouble(0));
		Assert.Equal(new DateTime(2025, 1, 21), edr.GetDateTime(0));
	}

	[Fact]
	public void MultiSheetHeaders()
	{
		var file = GetFile("MultiSheet");
		var edr = ExcelDataReader.Create(file);
		var s = edr.GetColumnSchema();
		var c = s.Count;
		Assert.Equal(1, c);
		Assert.Equal("a", s[0].ColumnName);
		while (edr.Read()) ;
		Assert.True(edr.NextResult());
		s = edr.GetColumnSchema();
		c = s.Count;
		Assert.Equal(1, c);
		Assert.Equal("d", s[0].ColumnName);
		Assert.False(edr.NextResult());
	}

	[Fact]
	public void ChartSheet()
	{
		var file = GetFile();
		using var edr = ExcelDataReader.Create(file);

		Assert.Equal("Sheet1", edr.WorksheetName);
	}
	[Fact]
	public void MultiSheet3()
	{
		var file = GetFile("MultiSheet3");
		using var reader = ExcelDataReader.Create(file);

		Assert.Equal(3, reader.FieldCount);
		reader.NextResult();
		Assert.Equal(2, reader.FieldCount);
		reader.NextResult();
		Assert.Equal(0, reader.FieldCount);
	}

	[Fact]
	public void MultiSheetHeader()
	{
		var file = GetFile("MultiSheet2");
		using var edr = ExcelDataReader.Create(file);
		edr.NextResult();
		edr.NextResult();
		edr.Read();
		Assert.Equal(5, edr.FieldCount);
		for (int i = 0; i < edr.FieldCount; i++)
		{
			var expected = "" + (char)('v' + i);
			Assert.Equal(expected, edr.GetName(i));
		}

		for (int i = 0; i < edr.FieldCount; i++)
		{
			var expected = "" + (char)('1' + i);
			Assert.Equal(expected, edr.GetString(i));
		}
	}

	[Fact]
	public void MultiSheetNoHeader()
	{
		var opt = new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders };
		var file = GetFile("MultiSheet2");
		using var edr = ExcelDataReader.Create(file, opt);

		edr.NextResult();
		edr.NextResult();
		edr.Read();
		Assert.Equal(5, edr.FieldCount);
		// in no-headers mode the column names will be the Excel column names: A, B, C .. AA, AB, etc
		for (int i = 0; i < edr.FieldCount; i++)
		{
			var expected = "" + (char)('A' + i);
			Assert.Equal(expected, edr.GetName(i));
		}

		for (int i = 0; i < edr.FieldCount; i++)
		{
			var expected = "" + (char)('v' + i);
			Assert.Equal(expected, edr.GetString(i));
		}
	}

	// verify that accessor (GetString) throws when the reader is not in valid state for field access.
	[Fact]
	public void FieldAccessorsThrowWhenInvalid()
	{
		var file = GetFile("Init");
		using var edr = ExcelDataReader.Create(file);
		Assert.Equal("a", edr.GetName(0));
		Assert.Equal("b", edr.GetName(1));
		Assert.Equal("c", edr.GetName(2));
		// invalid before calling Read
		Assert.Throws<InvalidOperationException>(() => edr.GetString(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetString(1));
		Assert.Throws<InvalidOperationException>(() => edr.GetString(2));

		Assert.True(edr.Read());
		Assert.True(edr.Read());

		Assert.Equal("1", edr.GetString(0));
		Assert.Equal("2", edr.GetString(1));
		Assert.Equal("3", edr.GetString(2));

		Assert.False(edr.Read());
		// invalid after Read has returned false
		Assert.Throws<InvalidOperationException>(() => edr.GetString(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetString(1));
		Assert.Throws<InvalidOperationException>(() => edr.GetString(2));
	}

	// verify that all expected accessors throw when the reader is not in valid state for field access.
	[Fact]
	public async Task AllFieldAccessorsThrowWhenInvalid()
	{
		var file = GetFile("Init");
		using var edr = ExcelDataReader.Create(file);
		Assert.Equal("a", edr.GetName(0));
		Assert.Equal("b", edr.GetName(1));
		Assert.Equal("c", edr.GetName(2));
		// invalid before calling Read
		Assert.Throws<InvalidOperationException>(() => edr.GetString(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetBoolean(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetByte(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetChar(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetDateTime(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetDecimal(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetDouble(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetError(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetExcelDataType(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetExcelValue(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetFieldValue<string>(0));
		await Assert.ThrowsAsync<InvalidOperationException>(async () => await edr.GetFieldValueAsync<string>(0, TestContext.Current.CancellationToken));
		Assert.Throws<InvalidOperationException>(() => edr.GetFloat(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetFormat(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetFormulaError(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetGuid(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetInt16(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetInt32(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetInt64(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetStream(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetTextReader(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetTimeSpan(0));
		Assert.Throws<InvalidOperationException>(() => edr.GetValue(0));
		object[] values = new object[3];
		Assert.Throws<InvalidOperationException>(() => edr.GetValues(values));
		Assert.Throws<InvalidOperationException>(() => edr.IsDBNull(0));
		await Assert.ThrowsAsync<InvalidOperationException>(async () => await edr.IsDBNullAsync(0, TestContext.Current.CancellationToken));
	}

	[Fact]
	public void TrailingBlank()
	{
		var file = GetFile("TrailingBlank");
		using var edr = ExcelDataReader.Create(file);
		Assert.True(edr.Read());
		Assert.Equal("b", edr.GetString(0));
		Assert.True(edr.Read());
		Assert.Equal("", edr.GetString(0));
		Assert.True(edr.Read());
		Assert.Equal("c", edr.GetString(0));
		var x = edr.Read();
		var y = edr.RowFieldCount;
	}

	[Fact]
	public void TrailingBlankNoSkip()
	{
		var file = GetFile("TrailingBlank");
		var opt = new ExcelDataReaderOptions { IgnoreEmptyTrailingRows = false };
		using var edr = ExcelDataReader.Create(file, opt);
		Assert.True(edr.Read());
		Assert.Equal("b", edr.GetString(0));
		Assert.True(edr.Read());
		Assert.Equal("", edr.GetString(0));
		Assert.True(edr.Read());
		Assert.Equal("c", edr.GetString(0));
		while (edr.RowNumber < 10)
		{
			Assert.True(edr.Read());
			Assert.Equal("", edr.GetString(0));
			Assert.Equal(0, edr.RowFieldCount);
		}
		Assert.False(edr.Read());
	}

	[Fact]
	public void HiddenCol()
	{
		var name = GetFile();
		var opt = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders
		};
		var edr = ExcelDataReader.Create(name, opt);
		var s = edr.GetColumnSchema();
		Assert.Equal(3, s.Count);
		Assert.True(s[1].IsHidden);
		edr.Read();
		Assert.Equal("a", edr.GetString(0));
		Assert.Equal("b", edr.GetString(1));
		Assert.Equal("c", edr.GetString(2));
	}

	[Fact]
	public void HiddenRow()
	{
		var name = GetFile();
		var opt = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders
		};
		var edr = ExcelDataReader.Create(name, opt);
		Assert.True(edr.Read());
		Assert.False(edr.IsRowHidden);
		Assert.Equal(1, edr.GetInt32(0));
		Assert.True(edr.Read());
		Assert.True(edr.IsRowHidden);
		Assert.Equal(2, edr.GetInt32(0));
		Assert.True(edr.Read());
		Assert.False(edr.IsRowHidden);
		Assert.Equal(3, edr.GetInt32(0));
		Assert.False(edr.Read());
	}

	[Fact]
	public void HiddenRowSkip()
	{
		var name = GetFile("HiddenRow");
		var opt = new ExcelDataReaderOptions
		{
			Schema = ExcelSchema.NoHeaders,
			ReadHiddenRows = false
		};
		var edr = ExcelDataReader.Create(name, opt);
		Assert.True(edr.Read());
		Assert.False(edr.IsRowHidden);
		Assert.Equal(1, edr.GetInt32(0));
		Assert.True(edr.Read());
		Assert.False(edr.IsRowHidden);
		Assert.Equal(3, edr.GetInt32(0));
		Assert.False(edr.Read());
	}

	[Fact]
	public void TimeSpanAsString()
	{
		var file = GetFile("DateTime");
		using var edr = ExcelDataReader.Create(file);

		edr.Read();
		var ts = edr.GetTimeSpan(3);
		Assert.Equal(TimeSpan.Zero, ts);
		var val = edr.GetValue(3);
		Assert.Equal("00:00:00", val);
		var str = edr.GetString(3);
		Assert.Equal("00:00:00", str);

		edr.Read();
		ts = edr.GetTimeSpan(3);
		Assert.Equal(TimeSpan.FromMinutes(144), ts);
		val = edr.GetValue(3);
		Assert.Equal("02:24:00", val);
		str = edr.GetString(3);
		Assert.Equal("02:24:00", str);
	}

	[Fact]
	public void TimeSpanDefault()
	{
		var file = GetFile("TimeSpan");
		using var edr = ExcelDataReader.Create(file, new() { Schema = ExcelSchema.NoHeaders });
		edr.Read();
		// the string returned will be .NET TimeSpan string
		// which doesn't match what Excel displays, where hours
		// is the largest unit. I think this is reasonable, since
		// the TimeSpan.Parse would otherwise produce an incorrect value
		var val = edr.GetValue(0);
		Assert.Equal("3.03:23:53.605", val);
		var str = edr.GetString(0);
		Assert.Equal("3.03:23:53.605", str);
		// The returned TimeSpan is rounded to ms.
		var ts = edr.GetTimeSpan(0);
		Assert.Equal(new TimeSpan(0, 75, 23, 53, 605), ts);
		var dt = edr.GetDateTime(0);
		Assert.Equal(new DateTime(1900, 1, 3, 3, 23, 53, 605), dt);

		edr.Read();
		val = edr.GetValue(0);
		Assert.Equal("03:23:53.605", val);
		str = edr.GetString(0);
		Assert.Equal("03:23:53.605", str);
		// The returned TimeSpan is rounded to ms.
		ts = edr.GetTimeSpan(0);
		Assert.Equal(new TimeSpan(0, 3, 23, 53, 605), ts);
		dt = edr.GetDateTime(0);
		// For numeric values [0,1) Excel displays 1900-1-0, which is not a date
		// So we push these values to DateTime.MinValue, to try to isolate
		// the time component.
		Assert.Equal(new DateTime(1, 1, 1, 3, 23, 53, 605), dt);
	}


	[Fact]
	public void TimeSpanDynamic()
	{
		var file = GetFile("TimeSpan");
		using var edr = ExcelDataReader.Create(file, new() { Schema = ExcelSchema.DynamicNoHeaders });
		edr.Read();
		// the string returned will be .NET TimeSpan string
		// which doesn't match what Excel displays, where hours
		// is the largest unit. I think this is reasonable, since
		// the TimeSpan.Parse would otherwise produce an incorrect value
		var val = edr.GetValue(0);
		Assert.Equal(new TimeSpan(3, 3, 23, 53, 605), val);
		var str = edr.GetString(0);
		Assert.Equal("3.03:23:53.605", str);
		// The returned TimeSpan is rounded to ms.
		var ts = edr.GetTimeSpan(0);
		Assert.Equal(new TimeSpan(0, 75, 23, 53, 605), ts);
		var dt = edr.GetDateTime(0);
		Assert.Equal(new DateTime(1900, 1, 3, 3, 23, 53, 605), dt);

		edr.Read();
		val = edr.GetValue(0);
		Assert.Equal(new TimeSpan(0, 3, 23, 53, 605), val);
		str = edr.GetString(0);
		Assert.Equal("03:23:53.605", str);
		// The returned TimeSpan is rounded to ms.
		ts = edr.GetTimeSpan(0);
		Assert.Equal(new TimeSpan(0, 3, 23, 53, 605), ts);
		dt = edr.GetDateTime(0);
		// For numeric values [0,1) Excel displays 1900-1-0, which is not a date
		// So we push these values to DateTime.MinValue, to try to isolate
		// the time component.
		Assert.Equal(new DateTime(1, 1, 1, 3, 23, 53, 605), dt);
	}

	class Col : DbColumn
	{
		public Col(Type type)
		{
			this.DataType = type;
			this.DataTypeName = type.Name;
			this.AllowDBNull = false;
		}
	}
	class DecimalOnlySchema : IExcelSchemaProvider
	{
		static readonly Col col = new Col(typeof(decimal));

		public DbColumn GetColumn(string sheetName, string name, int ordinal)
		{
			return col;
		}

		public int GetFieldCount(ExcelDataReader reader)
		{
			return reader.RowFieldCount;
		}

		public bool HasHeaders(string sheetName)
		{
			return false;
		}
	}

	[Fact]
	public void SchemaNumbers()
	{
		// providing a schema is primarily meant to 
		// allow consumers to interrogate the metdata
		// (GetFieldType, etc), and affect what is 
		// returned from GetValue calls, which should
		// be a (boxed) value of the schema-defined type

		var schema = new DecimalOnlySchema();
		var opt = new ExcelDataReaderOptions { 
			Schema = schema 
			//Schema = ExcelSchema.NoHeaders
		};
		var file = GetFile("Numbers");
		var edr = ExcelDataReader.Create(file, opt);

		edr.Read();

		Assert.Equal(3.3m, edr.GetDecimal(0));
		Assert.Equal(3.3m, edr.GetValue(0));
		Assert.Equal("3.3", edr.GetString(0));

		Assert.Throws<InvalidCastException>(() => edr.GetDecimal(1));
		Assert.Throws<InvalidCastException>(() => edr.GetValue(1));
		// we can still get the string representation of the double value.
		Assert.Equal("1E+77", edr.GetString(1));

		Assert.Equal(3.3333m, edr.GetDecimal(4));
		Assert.Equal(3.3333m, edr.GetValue(4));
		Assert.Equal("3.3333", edr.GetString(4));

		Assert.Equal(150000000m, edr.GetDecimal(6));
		Assert.Equal(150000000m, edr.GetValue(6));
		Assert.Equal("150000000", edr.GetString(6));

		Assert.Equal(0.00000015m, edr.GetDecimal(7));
		Assert.Equal(0.00000015m, edr.GetValue(7));
		// we get a string representing the double
		// this can't be parsed into a decimal directly,
		// but I think that's okay
		Assert.Equal("1.5E-07", edr.GetString(7));
	}

	[Fact]
	public void TryOpenWorksheetTest()
	{
		// GH#244
		var f = GetFile("MultiSheet");
		using var r = ExcelDataReader.Create(f);
		while (r.NextResult()) ;
		r.TryOpenWorksheet("Secondary");		
	}

#if NET6_0_OR_GREATER

	[Fact]
	public void DateTimeGetValue()
	{
		var sb =
			new Schema.Builder()
			.Add<double>("Value")
			.Add<DateOnly>("Date")
			.Add<DateTime>("DateTime")
			.Add<TimeSpan>("Time")
			.Build();

		var schema = new ExcelSchema(true, sb);
		var opts = new ExcelDataReaderOptions { Schema = schema };
		var file = GetFile("DateTime");
		using var edr = ExcelDataReader.Create(file, opts);

		for (int i = 0; i < 10; i++)
		{
			// skip the rows with the invalid dates
			edr.Read();
		}

		edr.Read();
		object value;
		value = edr.GetValue(0);
		Assert.IsType<double>(value);
		Assert.IsType<DateOnly>(edr.GetValue(1));
		Assert.IsType<DateTime>(edr.GetValue(2));
		Assert.IsType<TimeSpan>(edr.GetValue(3));
	}

#endif

	[Fact]
	public void NoHeaderFieldCount()
	{
		var file = GetFile("Date1900");
		var opt = new ExcelDataReaderOptions { Schema = DynamicNoHeadersSchema.Instance };
		using var edr = ExcelDataReader.Create(file, opt);
		Assert.Equal(1, edr.FieldCount);
	}


	class DynamicNoHeadersSchema : IExcelSchemaProvider
	{
		public static DynamicNoHeadersSchema Instance = new DynamicNoHeadersSchema();

		class Col : DbColumn
		{
			public Col(int ordinal)
			{
				this.ColumnOrdinal = ordinal;
				this.ColumnName = "a";
				this.AllowDBNull = true;
				this.DataType = typeof(object);
				this.DataTypeName = this.DataType.Name;
			}
		}

		public DbColumn GetColumn(string sheetName, string name, int ordinal)
		{
			return new Col(ordinal);
		}

		public bool HasHeaders(string sheetName)
		{
			return false;
		}

		public int GetFieldCount(ExcelDataReader reader)
		{
			return reader.RowFieldCount;
		}
	}

#if ASYNC

	[Fact]
	public async Task BasicAsync()
	{
		var name = GetFile("Big");
		await using var edr = await ExcelDataReader.CreateAsync(name, null, TestContext.Current.CancellationToken);
		while (await edr.ReadAsync(TestContext.Current.CancellationToken))
		{
			for (int i = 0; i < edr.RowFieldCount; i++)
			{
				edr.GetValue(i);
			}
		}
	}

	[Fact]
	public async Task StreamAsync()
	{
		var name = GetFile("Big");
		var stream = File.OpenRead(name);

		var testStream = new TestStream(stream);

		await using var edr = await ExcelDataReader.CreateAsync(testStream, this.WorkbookType, null, TestContext.Current.CancellationToken);
		while (await edr.ReadAsync( TestContext.Current.CancellationToken))
		{
			for (int i = 0; i < edr.RowFieldCount; i++)
			{
				edr.GetValue(i);
			}
		}

		// The stream should still be open, because we own it.
		Assert.False(testStream.IsClosed);
	}

	[Fact]
	public async Task OwnedStreamAsync()
	{
		var name = GetFile("Big");
		var stream = File.OpenRead(name);

		var testStream = new TestStream(stream);
		var opts = new ExcelDataReaderOptions { OwnsStream = true };
		await using var edr = await ExcelDataReader.CreateAsync(testStream, this.WorkbookType, opts, TestContext.Current.CancellationToken);
		while (await edr.ReadAsync(TestContext.Current.CancellationToken))
		{
			for (int i = 0; i < edr.RowFieldCount; i++)
			{
				edr.GetValue(i);
			}
		}
		// The stream should have been closed for us, due to OwnsStream = true.
		Assert.True(testStream.IsClosed);
	}

#endif
}


public sealed class XlsTests : XlsxTests
{
	private protected override string FileExtension => ".xls";

	public override ExcelWorkbookType WorkbookType => ExcelWorkbookType.Excel;

	[Fact]
	public void BoolErrBufferEnd()
	{
		// A2 holds 0.5, then A3:A5800 hold TRUE/FALSE (TRUE on every third row), saved by Excel.
		// One BoolErr record ends exactly at the end of the reader's buffer, which used to throw
		// IndexOutOfRangeException because the record's value was read as 4 bytes instead of 2.
		using var edr = ExcelDataReader.Create(GetFile(), new ExcelDataReaderOptions { Schema = ExcelSchema.NoHeaders });
		Assert.True(edr.Read());
		Assert.True(edr.Read());
		Assert.Equal(0.5, edr.GetDouble(0));
		int rows = 0, trues = 0;
		while (edr.Read())
		{
			Assert.Equal(ExcelDataType.Boolean, edr.GetExcelDataType(0));
			if (edr.GetBoolean(0)) trues++;
			rows++;
		}
		Assert.Equal(5798, rows);
		Assert.Equal(1933, trues);
	}
}

public sealed class XlsbTests : XlsxTests
{
	private protected override string FileExtension => ".xlsb";

	public override ExcelWorkbookType WorkbookType => ExcelWorkbookType.ExcelBinary;
}