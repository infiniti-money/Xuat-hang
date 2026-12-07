using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Cryptography;

namespace Hisa.App;

internal static class UpdaterTransferDiagnostics
{
    internal static async Task<List<string>> RunAsync()
    {
        var file=Path.Combine(Path.GetTempPath(),"hisa-transfer-"+Guid.NewGuid().ToString("N")+".partial");
        byte[] data=Enumerable.Range(0,100).Select(x=>(byte)x).ToArray();
        var digest=SHA256.HashData(data);
        var checks=new List<string>();
        var progress=new List<string>();
        var fake=new Fixture();
        using var client=new HttpClient(fake);
        Task Pull()=>AutoUpdater.DownloadInstallerAsync(client,new Uri("https://fixture.invalid/setup"),file,default,progress.Add);
        bool HashMatches()=>SHA256.HashData(File.ReadAllBytes(file)).SequenceEqual(digest);
        bool IsPartial()=>File.ReadAllBytes(file).SequenceEqual(data[..60]);
        async Task Reject<T>() where T:Exception
        {
            try {await Pull();}
            catch(T) {return;}
            throw new InvalidOperationException("Expected "+typeof(T).Name);
        }
        void Check(bool pass,string name)
        {
            if(!pass)throw new InvalidOperationException(name);
            checks.Add("Updater transfer: "+name);
        }
        void Add(long? range,HttpStatusCode status,byte[] body,int declared,int? from=null)
        {
            fake.Steps.Enqueue((range,()=>{
                var response=new HttpResponseMessage(status){Content=new ByteArrayContent(body)};
                response.Content.Headers.ContentLength=declared;
                if(from.HasValue)response.Content.Headers.ContentRange=new ContentRangeHeaderValue(from.Value,99,100);
                return response;
            }));
        }
        try
        {
            fake.Steps.Enqueue((null,()=>{
                var response=new HttpResponseMessage(HttpStatusCode.OK){Content=new StreamContent(new StalledRead(data[..60]))};
                response.Content.Headers.ContentLength=100;
                return response;
            }));
            using(var guard=new CancellationTokenSource(TimeSpan.FromSeconds(4)))
            {
                try
                {
                    await AutoUpdater.DownloadInstallerAsync(client,new Uri("https://fixture.invalid/setup"),file,
                        guard.Token,progress.Add,TimeSpan.FromMilliseconds(80));
                    throw new InvalidOperationException("Expected idle timeout");
                }
                catch(IOException ex) when (ex.Message.Contains("không nhận thêm dữ liệu")) { }
            }
            Check(IsPartial() && progress.Any(s=>s.Contains("60%")),"Luồng dừng ở 60% thoát chờ và giữ phần tải dở");
            Add(60,HttpStatusCode.PartialContent,data[60..],40,60);
            await Pull();
            Check(HashMatches(),"Thử lại sau đứng tải dùng HTTP 206, khớp SHA-256");
            File.Delete(file);
            Add(null,HttpStatusCode.OK,data[..60],100);
            await Reject<IOException>();
            Check(IsPartial() && progress.Any(s=>s.Contains("60%")),"Tải hụt ở 60% giữ phần tải dở");
            Add(60,HttpStatusCode.PartialContent,data[60..],40,60);
            await Pull();
            Check(HashMatches(),"HTTP 206 nối tiếp, khớp SHA-256");
            File.WriteAllBytes(file,data[..60]);
            Add(60,HttpStatusCode.OK,data,100);
            await Pull();
            Check(HashMatches(),"HTTP 200 tải lại từ đầu");
            File.WriteAllBytes(file,data[..60]);
            Add(60,HttpStatusCode.PartialContent,data[59..],41,59);
            await Reject<InvalidDataException>();
            Check(IsPartial(),"HTTP 206 lệch Range bị từ chối, giữ phần tải dở");
            Add(60,HttpStatusCode.RequestedRangeNotSatisfiable,[],0);
            Add(null,HttpStatusCode.OK,data,100);
            await Pull();
            Check(HashMatches(),"HTTP 416 thử lại không Range");
            return checks;
        }
        finally {if(File.Exists(file))File.Delete(file);}
    }

    private sealed class StalledRead(byte[] first):MemoryStream(first)
    {
        public override async ValueTask<int> ReadAsync(Memory<byte> buffer,CancellationToken cancellationToken=default)
        {
            if(Position<Length)return await base.ReadAsync(buffer,cancellationToken);
            await Task.Delay(Timeout.Infinite,cancellationToken);
            return 0;
        }
    }

    private sealed class Fixture:HttpMessageHandler
    {
        internal readonly Queue<(long? Offset, Func<HttpResponseMessage> Reply)> Steps=new();
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request,CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var (offset,reply)=Steps.Dequeue();
            var range=request.Headers.Range;
            if(range?.Ranges.Single().From!=offset || (range!=null &&
                (range.Unit!="bytes" || range.Ranges.Single().To!=null)))
                throw new InvalidOperationException("Range không đúng");
            return Task.FromResult(reply());
        }
    }
}
