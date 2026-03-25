using System.Threading.Tasks;

namespace SharePointOnPremRestAPI.Services
{
    public interface ISharePointService
    {
        Task<string> GetListNameAsync(string listName);
    }
}
