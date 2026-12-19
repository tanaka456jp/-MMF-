using System.Net;
internal sealed class PublicFxFixtureHandler(byte[] file):HttpMessageHandler
{
    public List<string> Requests {get;}=[];
    public bool Fail {get;set;}
    public bool CancelResponse {get;set;}
    protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token)
    {
        if(request.Method!=HttpMethod.Get||request.Content!=null)throw new InvalidOperationException("Unexpected request.");
        Requests.Add(request.RequestUri!.AbsoluteUri);
        if(CancelResponse)return Task.FromException<HttpResponseMessage>(new OperationCanceledException());
        return Task.FromResult(Fail?new HttpResponseMessage(HttpStatusCode.ServiceUnavailable):
            new HttpResponseMessage(HttpStatusCode.OK){Content=new ByteArrayContent(file)});
    }
}
