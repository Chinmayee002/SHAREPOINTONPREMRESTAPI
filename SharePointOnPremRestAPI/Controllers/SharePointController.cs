using Microsoft.AspNetCore.Mvc;
using SharePointOnPremRestAPI.Services;
using System.Text.Json;

namespace SharePointOnPremRestAPI.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class SharePointController : ControllerBase
    {
        private readonly ISharePointService _spService;

        public SharePointController(ISharePointService spService)
        {
            _spService = spService;
        }

        [HttpGet("getListName")]
        public async Task<IActionResult> GetListName([FromQuery] string listName)
        {
            if (string.IsNullOrEmpty(listName))
                return BadRequest("listName is required.");

            var result = await _spService.GetListNameAsync(listName);
           // return Ok(result);
            // Convert string → JSON Document → return real JSON
            var jsonObj = JsonSerializer.Deserialize<JsonElement>(result);

            return Ok(jsonObj);
        }
    }
}
