using CellTrace.Presentation.WebView;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class ViewerNavigationWaiterTests
{
    private const string PageUrl = "https://viewer.test/";

    [Test]
    public async Task WaitsForTheFirstMatchingNavigationId()
    {
        var waiter = new ViewerNavigationWaiter(PageUrl, TimeSpan.FromSeconds(2));
        var waiting = waiter.WaitAsync();

        waiter.NavigationStarting("https://other.test/", 1);
        waiter.NavigationCompleted(1, true, "");
        waiter.NavigationStarting(PageUrl, 2);
        waiter.NavigationCompleted(3, true, "");

        Assert.That(waiting.IsCompleted, Is.False);
        waiter.NavigationCompleted(2, true, "");
        await waiting;
    }

    [Test]
    public async Task FailedNavigationReportsItsReason()
    {
        var waiter = new ViewerNavigationWaiter(PageUrl, TimeSpan.FromSeconds(2));
        waiter.NavigationStarting(PageUrl, 4);
        waiter.NavigationCompleted(4, false, "HTTP 500");

        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => waiter.WaitAsync());

        Assert.That(error!.Message, Is.EqualTo("HTTP 500"));
    }

    [Test]
    public async Task MissingNavigationCompletionTimesOutWithRestartGuidance()
    {
        var waiter = new ViewerNavigationWaiter(PageUrl, TimeSpan.FromMilliseconds(20));

        var error = await Assert.ThrowsAsync<TimeoutException>(() => waiter.WaitAsync());

        Assert.That(error!.Message, Does.Contain("画面の読み込みが"));
        Assert.That(error.Message, Does.Contain("アプリを起動し直してください"));
    }
}
