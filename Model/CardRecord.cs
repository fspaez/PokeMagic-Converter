namespace Converter.Model
{
    public record CardRecord(
        int Cantidad,
        string Nombre,
        string Expansion,
        string Codigo,
        string Foil,
        string Notas = ""
    );
}
