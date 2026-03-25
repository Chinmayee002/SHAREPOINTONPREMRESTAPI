using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.SharePoint.Client;
using SharePointOnPremRestAPI.Services;
using System.Net;

namespace SharePointOnPremRestAPI.Services
{
    public class SharePointService : ISharePointService
    {
        //private readonly string _siteUrl;

        //public SharePointService()
        //{
        //    _siteUrl = "http://essvirwin404:2025/sites/chinmayee";

            
        //}

        //private ClientContext CreateContext()
        //{
        //    var ctx = new ClientContext(_siteUrl)
        //    {
        //        Credentials = new NetworkCredential("sharepoint", "Essbbsr@2024#$", "essbbsr")
        //        // Or use explicit domain user:
        //        // Credentials = new NetworkCredential("user", "password", "DOMAIN");
        //    };

        //    return ctx;
        //}

        public async Task<string> GetListNameAsync(string listName)
        {
            string siteUrl = "http://essvirwin404:2025/sites/chinmayee";
            // Configure HttpClient to use NTLM/Windows Authentication
            var handler = new HttpClientHandler()
            {
                Credentials = new NetworkCredential("sharepoint", "Essbbsr@2024#$", "essbbsr"),
                PreAuthenticate = true, // Ensure credentials are sent with the initial request
                UseDefaultCredentials = false
            };

            HttpClient _client  = new HttpClient(handler);
            // SharePoint REST returns verbose JSON by default; accept this format
            _client.DefaultRequestHeaders.Add("Accept", "application/json;odata=verbose");

            _client.DefaultRequestHeaders.Add("Content-Type", "application/json;odata=verbose");

             var url = $"{siteUrl}/_api/web/lists/getbytitle('{listName}')/items?format=json";
            //var url = $"{siteUrl}/_api/web/lists/getbytitle('{listName}')/items";
            var result = await _client.GetAsync(url);
            result.EnsureSuccessStatusCode(); // Throws if 4xx or 5xx status
            return await result.Content.ReadAsStringAsync();


        }

    }
}
