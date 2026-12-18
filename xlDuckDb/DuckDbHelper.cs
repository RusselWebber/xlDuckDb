using DuckDB.NET.Data;
using DuckDB.NET.Native;
using ExcelDna.Integration;
using System.Buffers;
using System.Collections;
using System.Diagnostics.CodeAnalysis;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace xlDuckDb;

public static class DuckDbHelper
{
    // Targets ~32 KB per rented object[] on 64-bit .NET, keeping chunks off the Large Object Heap.
    private const int TargetChunkElements = 4096;

    private static readonly DateTime ExcelEpoch = new(1899, 12, 30);
    private static readonly object BoxedTrue = true;
    private static readonly object BoxedFalse = false;
    private static readonly Int128 MinLongAsInt128 = long.MinValue;
    private static readonly Int128 MaxLongAsInt128 = long.MaxValue;
    private static readonly UInt128 MaxLongAsUInt128 = (ulong)long.MaxValue;

    private enum ColumnKind : byte
    {
        Other,
        Int128,
        UInt128,
        Int64,
        UInt64,
        Int32,
        UInt32,
        Decimal,
        Single,
        Double,
        Boolean,
        String,
        Blob,
        TimeSpan,
        TimeTz,
        DateOnly,
        Guid,
        Json
    }

    [Experimental("DuckDBNET001")]
    public static object[,] ExecuteQuery(string query, string dataSource = "", string[]? cacheKeys = null)
    {
        if (string.IsNullOrEmpty(query))
            throw new ArgumentException("Value cannot be null or empty.", nameof(query));

        var connectionString = $"Data Source={(string.IsNullOrEmpty(dataSource) ? ":memory:" : dataSource)}";
        using var connection = new DuckDBConnection(connectionString);
        connection.Open();

        if (cacheKeys != null && query.Contains("xlRange", StringComparison.Ordinal))
        {
            connection.RegisterTableFunction<string>(
                "xlRange",
                ExcelRangeTableFunctions.ResultCallback,
                ExcelRangeTableFunctions.MapperCallback);

            query = SubstituteExcelRanges(query, cacheKeys);
        }

        using var command = connection.CreateCommand();
        command.CommandText = query;

        using var reader = command.ExecuteReader();
        if (!reader.HasRows || reader.IsClosed || reader.FieldCount <= 0)
            return new object[,] { { ExcelError.ExcelErrorNA } };

        return ReadResults(reader);
    }

    private static string SubstituteExcelRanges(string query, string[] cacheKeys)
    {
        if (cacheKeys.Length == 1)
            return ReplaceSingleXlRange(query, BuildXlRangeCall(cacheKeys[0]));

        for (var i = 0; i < cacheKeys.Length; i++)
        {
            var placeholder = $"xlRange[{i + 1}]";
            if (query.Contains(placeholder, StringComparison.Ordinal))
                query = query.Replace(placeholder, BuildXlRangeCall(cacheKeys[i]), StringComparison.Ordinal);
        }

        return query;
    }

    private static string ReplaceSingleXlRange(string query, string replacement)
    {
        const string token = "xlRange";
        var index = query.IndexOf(token, StringComparison.Ordinal);
        if (index < 0)
            return query;

        var sb = new StringBuilder(query.Length + replacement.Length);
        var pos = 0;

        while (index >= 0)
        {
            sb.Append(query, pos, index - pos);
            sb.Append(replacement);

            pos = index + token.Length;
            if (query.AsSpan(pos).StartsWith("[1]", StringComparison.Ordinal))
                pos += 3;

            index = query.IndexOf(token, pos, StringComparison.Ordinal);
        }

        sb.Append(query, pos, query.Length - pos);
        return sb.ToString();
    }

    private static string BuildXlRangeCall(string cacheKey)
    {
        ArgumentNullException.ThrowIfNull(cacheKey);
        var base64CacheKey = Convert.ToBase64String(Encoding.Unicode.GetBytes(cacheKey));
        return $"xlRange($${base64CacheKey}$$)";
    }

    private static object[,] ReadResults(DuckDBDataReader reader)
    {
        var fieldCount = reader.FieldCount;
        Span<ColumnKind> columnKinds = fieldCount <= 64
            ? stackalloc ColumnKind[fieldCount]
            : new ColumnKind[fieldCount];

        var rowsPerChunk = Math.Max(1, TargetChunkElements / fieldCount);
        var chunkCapacity = rowsPerChunk * fieldCount;
        var objectPool = ArrayPool<object>.Shared;
        var chunks = new List<object[]>();

        try
        {
            var currentChunk = objectPool.Rent(chunkCapacity);
            chunks.Add(currentChunk);

            for (var i = 0; i < fieldCount; i++)
            {
                currentChunk[i] = reader.GetName(i);
                columnKinds[i] = ClassifyColumnType(reader.GetFieldType(i));
            }

            var rowCount = 1;
            var rowInChunk = 1;

            while (reader.Read())
            {
                if (rowInChunk == rowsPerChunk)
                {
                    currentChunk = objectPool.Rent(chunkCapacity);
                    chunks.Add(currentChunk);
                    rowInChunk = 0;
                }

                var rowOffset = rowInChunk * fieldCount;
                for (var i = 0; i < fieldCount; i++)
                {
                    var cellIndex = rowOffset + i;
                    if (reader.IsDBNull(i))
                    {
                        currentChunk[cellIndex] = ExcelError.ExcelErrorNA;
                        continue;
                    }

                    object value;
                    switch (columnKinds[i])
                    {
                        case ColumnKind.Double:
                            {
                                var d = reader.GetDouble(i);
                                if (double.IsFinite(d))
                                    value = d;
                                else
                                    value = ExcelError.ExcelErrorNum;
                                break;
                            }
                        case ColumnKind.String:
                            value = reader.GetString(i);
                            break;
                        case ColumnKind.Int64:
                            value = reader.GetInt64(i);
                            break;
                        case ColumnKind.Int32:
                            value = reader.GetInt32(i);
                            break;
                        case ColumnKind.Boolean:
                            value = reader.GetBoolean(i) ? BoxedTrue : BoxedFalse;
                            break;
                        case ColumnKind.DateOnly:
                            value = reader.GetDateTime(i);
                            break;
                        case ColumnKind.Decimal:
                            value = decimal.ToDouble(reader.GetDecimal(i));
                            break;
                        case ColumnKind.Single:
                            {
                                var f = reader.GetFloat(i);
                                if (float.IsFinite(f))
                                    value = (double)f;
                                else
                                    value = ExcelError.ExcelErrorNum;
                                break;
                            }
                        case ColumnKind.Int128:
                            {
                                var i128 = reader.GetFieldValue<Int128>(i);
                                if (i128 < MinLongAsInt128 || i128 > MaxLongAsInt128)
                                    value = ExcelError.ExcelErrorNum;
                                else
                                    value = (long)i128;
                                break;
                            }
                        case ColumnKind.UInt128:
                            {
                                var u128 = reader.GetFieldValue<UInt128>(i);
                                if (u128 > MaxLongAsUInt128)
                                    value = ExcelError.ExcelErrorNum;
                                else
                                    value = (long)u128;
                                break;
                            }
                        case ColumnKind.UInt64:
                            {
                                var u64 = reader.GetFieldValue<ulong>(i);
                                if (u64 > long.MaxValue)
                                    value = ExcelError.ExcelErrorNum;
                                else
                                    value = (long)u64;
                                break;
                            }
                        case ColumnKind.UInt32:
                            value = (long)reader.GetFieldValue<uint>(i);
                            break;
                        case ColumnKind.Blob:
                            value = ReadBlobAsUtf8(reader, i);
                            break;
                        case ColumnKind.TimeSpan:
                            {
                                var tsv = reader.GetValue(i);
                                value = tsv switch
                                {
                                    DuckDBTimeOnly tsvDdb => ExcelEpoch + TimeSpan.FromTicks(tsvDdb.Ticks),
                                    TimeSpan tsvNet => ExcelEpoch + tsvNet,
                                    _ => SanitizeValue(tsv)
                                };
                                break;
                            }
                        case ColumnKind.TimeTz:
                            value = ExcelEpoch + TimeSpan.FromTicks(((DateTimeOffset)reader.GetValue(i)).Ticks);
                            break;
                        case ColumnKind.Guid:
                            value = reader.GetGuid(i).ToString();
                            break;
                        case ColumnKind.Json:
                            value = JsonSerializer.Serialize(reader.GetValue(i));
                            break;
                        default:
                            value = SanitizeValue(reader.GetValue(i));
                            break;
                    }

                    currentChunk[cellIndex] = value;
                }

                rowInChunk++;
                rowCount++;
            }

            return CopyChunksToArray(chunks, rowCount, rowsPerChunk, fieldCount);
        }
        finally
        {
            for (var i = 0; i < chunks.Count; i++)
            {
                objectPool.Return(chunks[i], clearArray: true);
            }
        }
    }

    private static object[,] CopyChunksToArray(
        List<object[]> chunks,
        int rowCount,
        int rowsPerChunk,
        int fieldCount)
    {
        var totalElements = checked(rowCount * fieldCount);
        var result = new object[rowCount, fieldCount];
        var destination = MemoryMarshal.CreateSpan(ref result[0, 0], totalElements);
        var maxChunkElements = rowsPerChunk * fieldCount;
        var remainingElements = totalElements;
        var destOffset = 0;

        for (var chunkIndex = 0; chunkIndex < chunks.Count; chunkIndex++)
        {
            var count = Math.Min(maxChunkElements, remainingElements);
            chunks[chunkIndex].AsSpan(0, count).CopyTo(destination.Slice(destOffset, count));
            destOffset += count;
            remainingElements -= count;
        }

        return result;
    }

    private static ColumnKind ClassifyColumnType(Type fieldType)
    {
        if (fieldType == typeof(double)) return ColumnKind.Double;
        if (fieldType == typeof(string)) return ColumnKind.String;
        if (fieldType == typeof(long)) return ColumnKind.Int64;
        if (fieldType == typeof(int)) return ColumnKind.Int32;
        if (fieldType == typeof(bool)) return ColumnKind.Boolean;
        if (fieldType == typeof(DateOnly)) return ColumnKind.DateOnly;
        if (fieldType == typeof(decimal)) return ColumnKind.Decimal;
        if (fieldType == typeof(float)) return ColumnKind.Single;
        if (fieldType == typeof(Int128)) return ColumnKind.Int128;
        if (fieldType == typeof(UInt128)) return ColumnKind.UInt128;
        if (fieldType == typeof(ulong)) return ColumnKind.UInt64;
        if (fieldType == typeof(uint)) return ColumnKind.UInt32;
        // Must precede IList because byte[] implements IList.
        if (fieldType == typeof(byte[])) return ColumnKind.Blob;
        if (fieldType == typeof(TimeSpan)) return ColumnKind.TimeSpan;
        if (fieldType == typeof(DateTimeOffset)) return ColumnKind.TimeTz;
        if (fieldType == typeof(Guid)) return ColumnKind.Guid;
        if (typeof(IList).IsAssignableFrom(fieldType) || typeof(IDictionary).IsAssignableFrom(fieldType))
            return ColumnKind.Json;

        return ColumnKind.Other;
    }

    private static string ReadBlobAsUtf8(DuckDBDataReader reader, int ordinal)
    {
        var bufferSize = reader.GetBytes(ordinal, 0, null, 0, 0);
        if (bufferSize <= 0)
            return string.Empty;

        if (bufferSize > Array.MaxLength)
            throw new InvalidOperationException(
                $"BLOB in column {ordinal} ({bufferSize} bytes) exceeds maximum supported array size.");

        var length = (int)bufferSize;
        var buffer = ArrayPool<byte>.Shared.Rent(length);
        try
        {
            var bytesRead = reader.GetBytes(ordinal, 0, buffer, 0, length);
            var count = (int)Math.Clamp(bytesRead, 0, length);
            return count == 0 ? string.Empty : Encoding.UTF8.GetString(buffer, 0, count);
        }
        finally
        {
            ArrayPool<byte>.Shared.Return(buffer);
        }
    }

    private static object SanitizeValue(object value) => value switch
    {
        double d when !double.IsFinite(d) => ExcelError.ExcelErrorNum,
        float f when !float.IsFinite(f) => ExcelError.ExcelErrorNum,
        _ => value
    };
}
