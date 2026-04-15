using PhoneFinder.Components;
using PhoneFinder.Services;

var builder = WebApplication.CreateBuilder(args);

builder.Services.AddRazorComponents()
    .AddInteractiveServerComponents(options =>
    {
        // Увеличиваем лимит для передачи данных через SignalR (для загрузки больших файлов)
        options.JSInteropDefaultCallTimeout = TimeSpan.FromMinutes(5);
    });

// Увеличиваем максимальный размер запроса для загрузки файлов
builder.Services.Configure<Microsoft.AspNetCore.Http.Features.FormOptions>(options =>
{
    options.MultipartBodyLengthLimit = 50 * 1024 * 1024; // 50 МБ
});

builder.Services.AddScoped<PhoneParserService>();
builder.Services.AddScoped<ExportService>();

var app = builder.Build();

// Configure the HTTP request pipeline.
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Error", createScopeForErrors: true);
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseAntiforgery();
app.MapStaticAssets();

app.MapRazorComponents<App>()
    .AddInteractiveServerRenderMode();

app.Run();
