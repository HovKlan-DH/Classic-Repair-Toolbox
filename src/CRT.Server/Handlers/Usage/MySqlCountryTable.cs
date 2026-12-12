using CRT.Server.Configuration;
using MySqlConnector;

namespace CRT.Server.Handlers.Usage
{
    // ###########################################################################################
    // ICountryTable over MariaDB - helligsoe.ip_country. An I/O boundary, untested like the other
    // MySql* classes; every decision is made around it (CountryTableLookup).
    //
    // *** NOT ONE OF THIS SERVICE'S TABLES. *** dennis.dk owns it: made by
    // /mydir/http/dennis.dk/include/ipcountry.sql and replaced whole, in one transaction, by the cron
    // job /mydir/http/dennis.dk/cron/ipcountry_getData.php every month, on the 2nd - DB-IP's "IP to Country Lite"
    // list, its IPv4 ranges one after another without gaps (ipFrom the key, ipTo, country, and
    // countryName in English). So the service only READS it, with a grant on that one table for its
    // database user (INSTALLING.md, "A country for each sender"), never on the database. A lookup
    // goes on while the job loads a new list - the transaction keeps the old one in sight until then.
    // ###########################################################################################
    public sealed class MySqlCountryTable : ICountryTable
    {
        // Named in full: the service's own database is crt_review (or crt_review_test). Written out in
        // both queries below too, as plain text - no SQL is ever put together from parts.
        public const string Table = "helligsoe.ip_country";

        private readonly string thisConnectionString;

        public MySqlCountryTable(ServerOptions options)
        {
            ArgumentNullException.ThrowIfNull(options);
            ArgumentException.ThrowIfNullOrWhiteSpace(options.ConnectionString);

            this.thisConnectionString = options.ConnectionString;
        }

        // The ranges follow each other without gaps, so the one with the highest first address at or
        // below an address holds it - by the key, one row read.
        public async Task<CountryRange?> RangeAtAsync(uint address, CancellationToken cancellationToken = default)
        {
            await using var connection = new MySqlConnection(this.thisConnectionString);
            await connection.OpenAsync(cancellationToken);

            await using MySqlCommand command = connection.CreateCommand();

            command.CommandText =
                "SELECT ipFrom, ipTo, country, countryName FROM helligsoe.ip_country WHERE ipFrom <= @address ORDER BY ipFrom DESC LIMIT 1;";
            command.Parameters.AddWithValue("@address", address);

            await using MySqlDataReader reader = await command.ExecuteReaderAsync(cancellationToken);

            if (!await reader.ReadAsync(cancellationToken))
                return null;

            return new CountryRange(
                Convert.ToUInt32(reader.GetValue(0)),
                Convert.ToUInt32(reader.GetValue(1)),
                reader.IsDBNull(2) ? string.Empty : reader.GetString(2),
                reader.IsDBNull(3) ? string.Empty : reader.GetString(3));
        }

        // Asked once while the service runs (the server's own country), so the scan of a column with no
        // index costs nothing worth one.
        public async Task<string?> NameOfAsync(string code, CancellationToken cancellationToken = default)
        {
            ArgumentNullException.ThrowIfNull(code);

            await using var connection = new MySqlConnection(this.thisConnectionString);
            await connection.OpenAsync(cancellationToken);

            await using MySqlCommand command = connection.CreateCommand();

            command.CommandText = "SELECT countryName FROM helligsoe.ip_country WHERE country = @code LIMIT 1;";
            command.Parameters.AddWithValue("@code", code);

            object? name = await command.ExecuteScalarAsync(cancellationToken);

            return name is null or DBNull ? null : Convert.ToString(name, System.Globalization.CultureInfo.InvariantCulture);
        }
    }
}
