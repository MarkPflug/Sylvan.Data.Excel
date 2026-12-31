using System.Globalization;

namespace Sylvan.Data.Excel;

/// <summary>
/// Options for controlling the behavior of an <see cref="ExcelDataReader"/>.
/// </summary>
public sealed class ExcelDataReaderOptions
{
	internal static readonly ExcelDataReaderOptions Default = new ExcelDataReaderOptions();

	/// <summary>
	/// Creates a new ExcelDataReaderOptions with the default values.
	/// </summary>
	public ExcelDataReaderOptions()
	{
		this.Schema = ExcelSchema.Default;
		this.Culture = CultureInfo.InvariantCulture;
		this.IgnoreEmptyTrailingRows = true;
		this.ReadHiddenRows = true;
	}

	/// <summary>
	/// Indicates that any trailing rows with empty cells should be ignored.
	/// Defaults to true.
	/// </summary>
	/// <remarks>
	/// By default, ExcelDataReader will ignore any rows at the end of the file that
	/// contain only empty cells. Skipping the empty rows requires reading data until either a non-empty
	/// row is found, or the end of the file. In some situations, this can require reading a million rows
	/// only to discover that there is no more data, which takes a measurable amount of time. This option
	/// allows consumers to have more control, and optionally stop reading when the first empty row is found
	/// with the expectation that it marks the end of the data.
	/// </remarks>
	public bool IgnoreEmptyTrailingRows { get; set; }

	/// <summary>
	/// Gets or sets the schema for the data in the workbook.
	/// </summary>
	public IExcelSchemaProvider Schema { get; set; }

	/// <summary>
	/// Indicates if a cell will appear null or throw an ExcelFormulaException when accesing a cell containing a formula error.
	/// Defaults to false, which causes errors to be thrown.
	/// This is been replaced by <see cref="FormulaErrorHandling"/>.
	/// </summary>
	[Obsolete("Use FormulaErrorHandling instead.")]
	public bool GetErrorAsNull {
		get
		{
			return this.FormulaErrorHandling == FormulaErrorHandling.Null;
		}
		set
		{
			this.FormulaErrorHandling =
				value
				? FormulaErrorHandling.Null
				: FormulaErrorHandling.Exception;
		}
	}

	/// <summary>
	/// Indicates how formula errors should be handled. By default, <see cref="FormulaErrorHandling.Exception"/> 
	/// will be used, which causes an exception to be thrown when cells with formula errors are accessed.
	/// </summary>
	public FormulaErrorHandling FormulaErrorHandling { get; set; }

	/// <summary>
	/// Indicates if hidden worksheets should be read, or skipped.
	/// Defaults to false, which skips hidden sheets.
	/// </summary>
	public bool ReadHiddenWorksheets { get; set; }

	/// <summary>
	/// Indicates if hidden rows should be read, or skipped.
	/// Defaults to true.
	/// </summary>
	public bool ReadHiddenRows { get; set; }

	/// <summary>
	/// The string which represents true values when reading boolean. Defaults to null.
	/// </summary>
	public string? TrueString { get; set; }

	/// <summary>
	/// The string which represents false values when reading boolean. Defaults to null.
	/// </summary>
	public string? FalseString { get; set; }

	/// <summary>
	/// A format string used to parse DateTime values.
	/// </summary>
	/// <remarks>
	/// This is only used in the very rare case that a date value is stored as a string
	/// in Excel, and is being accessed with GetDateTime() accessor.
	/// </remarks>
	public string? DateTimeFormat { get; set; }

	/// <summary>
	/// The culture to use when parsing values. 
	/// This is only used when accessing and converting values stored as a string.
	/// </summary>
	public StringComparer? HeaderComparer { get; set; }

	/// <summary>
	/// The culture to use when parsing values. 
	/// This is only used when accessing and converting values stored as a string.
	/// </summary>
	public CultureInfo Culture { get; set; }

	/// <summary>
	/// Indicates that the data stream should be disposed when the reader is disposed.
	/// </summary>
	public bool OwnsStream { get; set; }
}

/// <summary>
/// Specifies how to handle formula errors.
/// </summary>
public enum FormulaErrorHandling
{
	/// <summary>
	/// The default behavior. Formula errors will produce an exception when the field value is accessed.
	/// </summary>
	Exception = 0,

	/// <summary>
	/// Cells with formula errors will be read as if they were null/empty.
	/// </summary>
	Null = 1,

	/// <summary>
	/// Cells with formula errors will be read as the string representation of the error, for example "#DIV/0!".
	/// </summary>
	String = 2,
}