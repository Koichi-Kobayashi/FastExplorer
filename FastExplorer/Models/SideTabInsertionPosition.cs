using System.Text.Json;
using System.Text.Json.Serialization;

namespace FastExplorer.Models;

[JsonConverter(typeof(SideTabInsertionPositionConverter))]
public enum SideTabInsertionPosition
{
    End = 0,
    AfterSelected = 1
}

// Tolerate an invalid setting without discarding the user's other preferences/session.
public sealed class SideTabInsertionPositionConverter : JsonConverter<SideTabInsertionPosition>
{
    public override SideTabInsertionPosition Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
    {
        if (reader.TokenType == JsonTokenType.Number && reader.TryGetInt32(out int value) &&
            Enum.IsDefined((SideTabInsertionPosition)value))
            return (SideTabInsertionPosition)value;
        reader.Skip();
        return SideTabInsertionPosition.End;
    }

    public override void Write(Utf8JsonWriter writer, SideTabInsertionPosition value, JsonSerializerOptions options) =>
        writer.WriteNumberValue(Enum.IsDefined(value) ? (int)value : (int)SideTabInsertionPosition.End);
}
