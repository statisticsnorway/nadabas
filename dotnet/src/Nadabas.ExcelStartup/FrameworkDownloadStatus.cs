#if NADABAS_EXCEL_UPDATES
using System.Runtime.Serialization;

namespace Nadabas.ExcelStartup;

[DataContract]
internal sealed class FrameworkDownloadStatus
{
    [DataMember] internal string? Status { get; set; }
    [DataMember] internal string? Version { get; set; }
}
#endif
