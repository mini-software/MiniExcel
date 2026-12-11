using MiniExcelLib.OpenXml.Styles;

namespace MiniExcelLib.OpenXml;

public class OpenXmlConfiguration : MiniExcelBaseConfiguration
{
    internal static OpenXmlConfiguration Default => new();
    
    public bool FillMergedCells { get; set; }
    public TableStyles TableStyles { get; set; } = TableStyles.Default;
    public bool AutoFilter { get; set; } = true;
    public bool RightToLeft { get; set; } = false;
    public int FreezeRowCount { get; set; } = 1;
    public int FreezeColumnCount { get; set; } = 0;
    public bool EnableConvertByteArray { get; set; } = true;
    public bool EnableWriteFilePath{ get; set; } = true;
    public bool IgnoreTemplateParameterMissing { get; set; } = true;
    public bool EnableWriteNullValueCell { get; set; } = true;
    public bool WriteEmptyStringAsNull { get; set; } = false;
    public bool TrimColumnNames { get; set; } = true;
    public bool IgnoreEmptyRows { get; set; } = false;

    /// <summary>
    /// Maximum number of cells that may be synthesized for implicit empty rows during a query.
    /// Each synthesized row counts as one cell per column being read: the header columns when a header row is used,
    /// otherwise every column up to the last column of the sheet or the requested <c>endColumnIndex</c>, so a wide
    /// <c>QueryRange</c> reaches the limit after a few empty rows.
    /// The limit does not apply when <see cref="IgnoreEmptyRows" /> is enabled. Set to <see langword="null" /> to disable the limit.
    /// </summary>
    public long? MaxSynthesizedCells { get; set; } = 100_000;
    
    public StringStorageMode StringStorageMode { get; set; } =  StringStorageMode.Inline;
    public bool EnableSharedStringCache { get; set; } = true;
    public long SharedStringCacheSize { get; set; } = 5 * 1024 * 1024;
        
    /// <summary>
    /// The directory where the shared strings cache files are stored.
    /// It defaults to the system's temporary folder.
    /// </summary>
    public string SharedStringCachePath { get; set; } = Path.GetTempPath();

    public OpenXmlStyleOptions StyleOptions { get; set; } = new();
    public DynamicExcelSheetAttribute[]? DynamicSheets { get; set; }
    
    /// <summary>
    /// Calculate column widths automatically from each column value.
    /// </summary>
    public bool EnableAutoWidth { get; set; }
    public double MinWidth { get; set; } = 8.42857143;
    public double MaxWidth { get; set; } = 200;

    /// <summary>
    /// This option sets the maximum level of nesting a property in a model passed to the <see cref="OpenXmlTemplater" /> is allowed to have 
    /// </summary>
    public int RecursivePropertiesMaxDepth { get; set; } = 4;

    /// <summary>
    /// The level the exporter compresses every part of the file with: worksheets, styles, shared strings, pictures and the rest.
    /// It applies to <c>Export</c>, <c>InsertSheet</c> and <c>CopyAndAddSheet</c>. The templater, the editor and the FluentMapping exporter and templater do not use it.
    /// </summary>
    /// <remarks>
    /// <c>CopyAndAddSheet</c> compresses every part of the new file with this level. <c>InsertSheet</c> compresses the parts it writes or replaces with it
    /// and leaves the other parts as they are, so a file that was written with another level can end up with a mix of levels.
    /// <list type="bullet">
    /// <item><see cref="System.IO.Compression.CompressionLevel.Fastest" /> (the default) writes the quickest and gives the biggest file.</item>
    /// <item><see cref="System.IO.Compression.CompressionLevel.Optimal" /> gives a much smaller file for more CPU time, a good choice for large exports.</item>
    /// <item><c>SmallestSize</c> (.NET 6 and later) is the slowest. Its file is typically a few percent smaller than Optimal's, and on .NET 9 and later often not smaller at all.</item>
    /// <item><see cref="System.IO.Compression.CompressionLevel.NoCompression" /> stores the parts as they are.</item>
    /// </list>
    /// The size of the file does not depend on this setting only: from .NET 9 on, the same level compresses differently than on .NET 8.
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException">The value is not a <see cref="System.IO.Compression.CompressionLevel" /> of the running framework.</exception>
    public CompressionLevel CompressionLevel
    {
        get;
        set
        {
            if (!Enum.IsDefined(typeof(CompressionLevel), value))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The value is not a CompressionLevel supported by the running framework.");

            field = value;
        }
    } = CompressionLevel.Fastest;
}

public enum TableStyles
{
    None,
    Default
}

public enum StringStorageMode
{
    /// <summary>
    /// Prioritizes memory usage over file size during export by writing text directly to cells. 
    /// Ideal when exporting big datasets.
    /// </summary>
    Inline,

    /// <summary>
    /// Prioritizes file size over memory usage during export by storing unique strings in the sharedStrings table.
    /// Ideal for standard files with repetitive text.
    /// </summary>
    Shared
}
