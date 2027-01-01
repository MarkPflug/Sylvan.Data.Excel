
using System.Globalization;

namespace Sylvan.Data.Excel;

/// <summary>
/// Indicates the kind of data the format string represents.
/// </summary>
public enum FormatKind
{
	/// <summary>
	/// Format produces a string.
	/// </summary>
	String = 1,
	/// <summary>
	/// The format produces a number.
	/// </summary>
	Number,
	/// <summary>
	/// The format produces a date and possibly time.
	/// </summary>
	Date,
	/// <summary>
	/// The format produces a time with no date.
	/// </summary>
	Time,
}


/// <summary>
/// An Excel format object indicating how a cell value is displayed.
/// </summary>
public sealed class ExcelFormat
{
	internal static ExcelFormat Default = new ExcelFormat("G", FormatKind.Number);

	internal static Dictionary<int, ExcelFormat> CreateFormatCollection()
	{
		var dict = new Dictionary<int, ExcelFormat>();
		for (int i = 0; i < standardFormats.Length; i++)
		{
			var fmt = standardFormats[i];
			if (fmt != null)
				dict.Add(i, fmt);
		}
		return dict;
	}

	static readonly ExcelFormat LanguageDate = new ExcelFormat("m/d/yy", FormatKind.Date);
	static readonly ExcelFormat LanguageTime = new ExcelFormat("h:mm", FormatKind.Time);
	static readonly ExcelFormat LanguageTimeSeconds = new ExcelFormat("h:mm:ss", FormatKind.Time);

	// Chinese, Japanese and Korean Excel save some date and time formats as an id
	// with no format string. ECMA-376 part 1, 18.8.30 lists them. The string depends
	// on the language, so a format that the file defines for the same id comes first.
	// 34, 35, 52, 53, 55 and 56 are a date in some languages and a time in others,
	// so they are left as they were.
	internal static ExcelFormat? GetLanguageFormat(int id)
	{
		switch (id)
		{
			case 27:
			case 28:
			case 29:
			case 30:
			case 31:
			case 36:
			case 50:
			case 51:
			case 54:
			case 57:
			case 58:
				return LanguageDate;
			case 32:
				return LanguageTime;
			case 33:
				return LanguageTimeSeconds;
		}
		return null;
	}

	static FormatKind DetermineKind(string spec)
	{
		// TODO: this whole function could use some cleanup/rework.
		// passes test cases for now at least.

		bool hasTimeElements = false;
		bool hasNumberElements = false;

		int count;
		for (int i = 0; i < spec.Length; i++)
		{
			var c = spec[i];
			c = char.ToLowerInvariant(c);
			switch (c)
			{
				case '[':
					// detect if a timespan component exists in the format
					char code = '\0';
					const char Unknown = (char)1;
					for (var j = i + 1; j < spec.Length; j++)
					{
						c = spec[j];
						switch (c)
						{
							case 'm':
							case 'h':
							case 's':
								if (code == '\0')
								{
									code = c;
								}
								else
								{
									if (c != code)
									{
										code = Unknown;
									}
								}
								break;
							case ']':
								if (code > Unknown)
								{
									hasTimeElements = true;
								}
								i = j;
								break;
							default:
								code = Unknown;
								break;
						}						
					}
					break;
				case '\"':
					for (var j = i + 1; j < spec.Length; j++)
					{
						c = spec[j];
						if (c == '\"')
						{
							i = j;
							break;
						}
					}
					break;

				case 'a':
				case 'p':
					if (i + 1 < spec.Length)
					{
						c = char.ToLowerInvariant(spec[i + 1]);
						if (c == 'm')
						{
							i++;
						}
					}
					break;
				case '\\':
					i++;
					break;
				case '0':
				case '#':
					hasNumberElements = true;
					break;
				case 'y':
				case 'd':
					return FormatKind.Date;
				case ':':
					i++;
					count = 0;
					for (; i < spec.Length; i++)
					{
						c = spec[i];
						if (c == 'm')
						{
							count++;
							continue;
						}
					}
					if (count > 0)
					{
						hasTimeElements = true;
					}
					break;
				case 'm':
					count = 1;
					bool time = false;
					for (var j = i + 1; j < spec.Length; j++)
					{
						c = spec[j];
						if (c == 'm')
						{
							count++;
							i = j;
							continue;
						}
						if (c == ':')
						{
							i = j;
							hasTimeElements = true;
							time = true;
							break;
						}
						break;
					}
					if (time)
						break;

					return FormatKind.Date;
				case 'h':
				case 's':
					hasTimeElements = true;
					break;
			}
		}
		if (hasTimeElements)
			return FormatKind.Time;
		if (hasNumberElements)
			return FormatKind.Number;
		return FormatKind.String;
	}

	internal ExcelFormat(string spec)
	{
		this.Format = spec;
		this.Kind = DetermineKind(spec);
	}

	internal ExcelFormat(string spec, FormatKind kind, string? format = null)
	{
		this.Format = spec;
		this.Kind = kind;
	}

	/// <summary>
	/// Gets the format string.
	/// </summary>
	public string Format { get; private set; }

	/// <summary>
	/// Gets the kind of value the format string specifies.
	/// </summary>
	public FormatKind Kind { get; private set; }

	const string TimeSpanFmt = @"d\.hh\:mm\:ss\.FFF";
	const string TimeFmt = "HH:mm:ss.FFF";
	const string DateFmt = "yyyy-MM-dd";
	const string DateTimeFmt = DateFmt + "T" + TimeFmt;

	internal string FormatValue(double value, ExcelDataReader.DateMode mode, CultureInfo culture)
	{
		var kind = this.Kind;
		DateTime dt;
		switch (kind)
		{
			case FormatKind.Number:
				return value.ToString("G", culture);
			case FormatKind.Time:
				// for values rendered as time (not including date) that are in the
				// range 0-1 (which renders in Excel as 1900-01-00),
				// allow these to be reported as just the time component.
				if (value >= 0d && value < 1d)
				{
					// omit rendering the date when the value is in the range 0-1
					// this would render in Excel as the date 
					dt = DateTime.MinValue.AddDays(value);
					return dt.ToString(TimeFmt, CultureInfo.InvariantCulture);
				}
				if (ExcelDataReader.TryGetTimeSpan(value, out var ts))
				{
					return ts.ToString(TimeSpanFmt);
				}
				break;
			case FormatKind.Date:
				if (ExcelDataReader.TryGetDate(this, value, mode, out dt))
				{
					if (culture == CultureInfo.InvariantCulture)
					{
#if SPAN
						if (dt.TimeOfDay == TimeSpan.Zero)
						{
							return IsoDate.ToDateStringIso(dt);
						}
						else
						{
							return IsoDate.ToStringIso(dt, -3);
						}
#else
						if (dt.TimeOfDay == TimeSpan.Zero)
						{
							return dt.ToString(DateFmt);
						}
						else
						{
							return dt.ToString(DateTimeFmt);
						}
#endif
					}
					else
					{
						return dt.ToString(culture);
					}
				}
				// We arrive here for negative values which render in Excel as "########" (not meaningful)
				// or 1900-01-00 date, which isn't a valid date.
				// or 1900-02-29, which is a non-existent date.
				// The value can still be accessed via GetDouble.
				return string.Empty;
		}
		return value.ToString(culture);
	}

	internal static string FormatDate(int xfIdx, DateTime value)
	{
#if SPAN
		if (value.TimeOfDay == TimeSpan.Zero)
		{
			return IsoDate.ToDateStringIso(value);
		}
		else
		{
			return IsoDate.ToStringIso(value, -3);
		}
#else
		if (value.TimeOfDay == TimeSpan.Zero)
		{
			return value.ToString(DateFmt);
		}
		else
		{
			return value.ToString(DateTimeFmt);
		}
#endif
	}

	static readonly ExcelFormat[] standardFormats;

	static ExcelFormat()
	{
		var fmts = new ExcelFormat[50];
		fmts[0] = new ExcelFormat("General", FormatKind.Number, "G");
		fmts[1] = new ExcelFormat("0", FormatKind.Number);
		fmts[2] = new ExcelFormat("0.00", FormatKind.Number);
		fmts[3] = new ExcelFormat("#,##0", FormatKind.Number);
		fmts[4] = new ExcelFormat("#,##0.00", FormatKind.Number);
		// 5: "($#: //##0_);($#: //##0)"
		// 6: "($#: //##0_);[Red]($#: //##0)"
		// 7: "($#: //##0.00_);($#: //##0.00)"
		// 8: "($#: //##0.00_);[Red]($#: //##0.00)"
		fmts[9] = new ExcelFormat("0%", FormatKind.Number);
		fmts[10] = new ExcelFormat("0.00%", FormatKind.Number);
		fmts[11] = new ExcelFormat("0.00E+00", FormatKind.Number, "0.00E+0");
		// 12: "# ?/?"
		// 13: "# ??/??"
		fmts[14] = new ExcelFormat("m/d/yy", FormatKind.Date);
		fmts[15] = new ExcelFormat("d-mmm-yy", FormatKind.Date);
		fmts[16] = new ExcelFormat("d-mmm", FormatKind.Date);
		fmts[17] = new ExcelFormat("mmm-yy", FormatKind.Date);
		fmts[18] = new ExcelFormat("h:mm AM/PM", FormatKind.Time, "h:mm tt");
		fmts[19] = new ExcelFormat("h:mm:ss AM/PM", FormatKind.Time, "h:mm:ss tt");
		fmts[20] = new ExcelFormat("h:mm", FormatKind.Time, "h:mm");
		fmts[21] = new ExcelFormat("h:mm:ss", FormatKind.Time, "h:mm:ss");
		fmts[22] = new ExcelFormat("m/d/yy h:mm:ss", FormatKind.Date, "m/d/yy h:mm:ss");
		fmts[35] = new ExcelFormat("h:mm:ss", FormatKind.Time);

		fmts[37] = new ExcelFormat("#,##0 ;(#,##0)", FormatKind.Number, "#,##0;(#,##0)");
		fmts[38] = new ExcelFormat("#,##0 ;[Red](#,##0)", FormatKind.Number, "#,##0;(#,##0)");
		fmts[39] = new ExcelFormat("#,##0.00;(#,##0.00)", FormatKind.Number, "#,##0.00;(#,##0.00)");
		fmts[40] = new ExcelFormat("#,##0.00;[Red](#,##0.00)", FormatKind.Number, "#,##0.00;(#,##0.00)");

		//	41: "_(* #: //##0_);_(* #: //##0);(* \" - \"_);_(@_)"
		//	42: "_($* #: //##0_);_($* #: //##0);($* \" - \"_);_(@_)"
		//	43: "_(* #: //##0.00_);_(* #: //##0.00);(* \" - \"_);_(@_)"
		//	44: "_($* #: //##0.00_);_($* #: //##0.00);($* \" - \"_);_(@_)"
		fmts[45] = new ExcelFormat("mm:ss", FormatKind.Time, "mm:ss");
		fmts[46] = new ExcelFormat("[h]:mm:ss", FormatKind.Time, "h:mm:ss");
		fmts[47] = new ExcelFormat("mm:ss.0", FormatKind.Time, "mm:ss.f");

		fmts[48] = new ExcelFormat("##0.0E+0", FormatKind.Number);
		fmts[49] = new ExcelFormat("@", FormatKind.String);
		standardFormats = fmts;
	}

	/// <inheritdoc/>
	public override string ToString()
	{
		return this.Format + " (" + this.Kind + ")";
	}
}
