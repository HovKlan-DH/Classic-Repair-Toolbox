using CRT.Server.Handlers.Accounts;
using Microsoft.AspNetCore.Http;

namespace CRT.Server.Tests
{
    // ###########################################################################################
    // AccountEndpoints' own answers - the routes are a rim over AccountFlows, tested there; what a route answers by itself is
    // tested here.
    // ###########################################################################################
    public sealed class AccountEndpointsTests
    {
        // POST /api/accounts/register is refused for everybody since server 17.0.0 - 403, in words (owner decision, 2026-11-28) -
        // and stays mapped, as CRT 4.0.0's surface lists it.
        [Fact]
        public void Registering_an_account_is_refused_in_words()
        {
            IResult answer = AccountEndpoints.Register(new global::Handlers.DataHandling.RegisterAccountRequest("anna@example.com", "correct horse battery staple", "Anna"));

            Assert.Equal(StatusCodes.Status403Forbidden, Assert.IsAssignableFrom<IStatusCodeHttpResult>(answer).StatusCode);
            Assert.Contains(
                AccountEndpoints.RegistrationClosed,
                System.Text.Json.JsonSerializer.Serialize(Assert.IsAssignableFrom<IValueHttpResult>(answer).Value),
                StringComparison.Ordinal);
        }
    }
}
