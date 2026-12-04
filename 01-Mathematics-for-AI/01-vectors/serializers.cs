using System;
using System.Text;
using System.Net.Http; 
using System.Text.Json; 
using System.Text.Json.Serialization;

class Program{
  static async Task Main(String [] args){
    Details dt  = new Details();
    dt.title = "Learn";
    dt.body = "I want to learn More";
    dt.userId = 2786630;
    String json = JsonSerializer.Serialize(dt , MyJsonContext.Default.Details);
    StringContent content = new StringContent(json,Encoding.UTF8,"application/json");
    String url = "https://jsonplaceholder.typicode.com/posts";
    using HttpClient client = new HttpClient();
    HttpResponseMessage response = await client.PostAsync(url, content);
    String output = await response.Content.ReadAsStringAsync();
    Details? det = JsonSerializer.Deserialize<Details>(output, MyJsonContext.Default.Details);

    String? finall = Convert.ToString(det);
    if (det != null)
    {
        Console.WriteLine(det.title);
        Console.WriteLine(det.body);
        Console.WriteLine(det.userId);
    }




    
  }

}

class Details{
  public String title { get; set;} ="";
  public String body {get; set;} = "";
  public int userId {get; set;} = 0;
}
[JsonSerializable(typeof(Details))]
internal partial class MyJsonContext : JsonSerializerContext
{
}
