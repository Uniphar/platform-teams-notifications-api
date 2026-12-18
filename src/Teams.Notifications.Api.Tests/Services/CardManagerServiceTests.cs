namespace Teams.Notifications.Api.Tests.Services;

[TestClass]
[TestCategory("Unit")]
public class CardManagerServiceTests
{
    private readonly Mock<IChannelAdapter> _adapterMock;
    private readonly Mock<ITeamsCardEventPublisher> _cardEventPublisherMock;
    private readonly Mock<IConfiguration> _configMock;
    private readonly Mock<ILogger<CardManagerService>> _loggerMock;
    private readonly Mock<ICosmosMessageStore> _messageStoreMock;
    private readonly Mock<ITeamsManagerService> _teamsManagerServiceMock;
    private readonly Mock<ICustomEventTelemetryClient> _telemetryMock;

    public CardManagerServiceTests()
    {
        _adapterMock = new();
        _teamsManagerServiceMock = new();
        _cardEventPublisherMock = new();
        _messageStoreMock = new();
        _configMock = new();
        _configMock.Setup(c => c["AZURE_CLIENT_ID"]).Returns("client-id");
        _configMock.Setup(c => c["AZURE_TENANT_ID"]).Returns("tenant-id");
        _telemetryMock = new();
        _loggerMock = new();
    }

    private CardManagerService CreateService() => new(_adapterMock.Object, _teamsManagerServiceMock.Object, _messageStoreMock.Object, _configMock.Object, _loggerMock.Object, _telemetryMock.Object, _cardEventPublisherMock.Object);

    private static StoredMessage ChannelDoc(string teamId, string channelId, string jsonFileName, string uniqueId, string messageId) =>
        new()
        {
            Id = uniqueId,
            MessageId = messageId,
            TeamId = teamId,
            ChannelId = channelId,
            JsonFileName = jsonFileName,
            UniqueId = uniqueId,
            CardJson = "{}"
        };

    [TestMethod]
    public async Task DeleteCard_DeletesCard_WhenIdIsFound()
    {
        // Arrange
        var service = CreateService();
        _teamsManagerServiceMock.Setup(x => x.GetTeamIdAsync("team", CancellationToken.None)).ReturnsAsync("teamId");
        _teamsManagerServiceMock.Setup(x => x.CheckOrInstallBotIsInTeam("teamId", CancellationToken.None)).Returns(Task.CompletedTask);
        _teamsManagerServiceMock.Setup(x => x.GetChannelIdAsync("teamId", "channel", CancellationToken.None)).ReturnsAsync("channelId");
        _messageStoreMock
            .Setup(x => x.FindMessageByUniqueId("uid", CancellationToken.None))
            .ReturnsAsync(ChannelDoc("teamId", "channelId", "file.json", "uid", "msgId"));
        _adapterMock
            .Setup(x => x.ContinueConversationAsync(
                It.IsAny<ClaimsIdentity>(),
                It.IsAny<ConversationReference>(),
                It.IsAny<AgentCallbackHandler>(),
                It.IsAny<CancellationToken>()))
            .Returns(Task.CompletedTask);

        // Act
        await service.DeleteCardAsync("file.json", "uid", "team", "channel", CancellationToken.None);

        // Assert
        _adapterMock.Verify(x => x.ContinueConversationAsync(
                It.IsAny<ClaimsIdentity>(),
                It.Is<ConversationReference>(cr => cr.ActivityId == "msgId"),
                It.IsAny<AgentCallbackHandler>(),
                CancellationToken.None),
            Times.Once);
    }

    [TestMethod]
    public async Task DeleteCard_Throws_WhenIdNotFound()
    {
        // Arrange
        var service = CreateService();
        _teamsManagerServiceMock.Setup(x => x.GetTeamIdAsync(It.IsAny<string>(), It.IsAny<CancellationToken>())).ReturnsAsync("teamId");
        _teamsManagerServiceMock.Setup(x => x.CheckOrInstallBotIsInTeam(It.IsAny<string>(), It.IsAny<CancellationToken>())).Returns(Task.CompletedTask);
        _teamsManagerServiceMock.Setup(x => x.GetChannelIdAsync(It.IsAny<string>(), It.IsAny<string>(), It.IsAny<CancellationToken>())).ReturnsAsync("channelId");
        _messageStoreMock
            .Setup(x => x.FindMessageByUniqueId(It.IsAny<string>(), It.IsAny<CancellationToken>()))
            .ReturnsAsync((StoredMessage?)null);

        // Act & Assert
        await Assert.ThrowsExactlyAsync<InvalidOperationException>(() => service.DeleteCardAsync("file.json", "uid", "team", "channel", CancellationToken.None));
    }

    [TestMethod]
    public async Task CreateOrUpdate_CreatesNewCard_WhenNoExistingId()
    {
        // Arrange
        var service = CreateService();
        var model = new BaseTemplateModel { UniqueId = "uid" };
        _teamsManagerServiceMock.Setup(x => x.GetTeamIdAsync("team", CancellationToken.None)).ReturnsAsync("teamId");
        _teamsManagerServiceMock.Setup(x => x.CheckOrInstallBotIsInTeam("teamId", CancellationToken.None)).Returns(Task.CompletedTask);
        _teamsManagerServiceMock.Setup(x => x.GetOrCreateChannelIdAsync("teamId", "channel", CancellationToken.None)).ReturnsAsync("channelId");
        _messageStoreMock
            .Setup(x => x.FindMessageByUniqueId("uid", CancellationToken.None))
            .ReturnsAsync((StoredMessage?)null);
        _messageStoreMock
            .Setup(x => x.UpsertAsync(It.IsAny<StoredMessage>(), CancellationToken.None))
            .Returns(Task.CompletedTask);
        _cardEventPublisherMock
            .Setup(x => x.PublishCardCreatedAsync("uid", It.IsAny<string>(), "WelcomeCard", false, CancellationToken.None))
            .Returns(Task.CompletedTask);

        _adapterMock
            .Setup(x => x.ContinueConversationAsync(
                It.IsAny<ClaimsIdentity>(),
                It.IsAny<ConversationReference>(),
                It.IsAny<AgentCallbackHandler>(),
                It.IsAny<CancellationToken>()))
            .Returns((ClaimsIdentity _, ConversationReference _, AgentCallbackHandler callback, CancellationToken ct) =>
            {
                var turnContext = new Mock<ITurnContext>();
                turnContext
                    .Setup(t => t.SendActivityAsync(It.IsAny<IActivity>(), ct))
                    .ReturnsAsync(new ResourceResponse("msg-1"));
                turnContext
                    .Setup(t => t.UpdateActivityAsync(It.IsAny<IActivity>(), ct))
                    .ReturnsAsync(new ResourceResponse("msg-1"));

                return callback(turnContext.Object, ct);
            });

        // Act
        await service.CreateOrUpdateAsync("WelcomeCard.json", null, model, "team", "channel", CancellationToken.None);

        // Assert
        _adapterMock.Verify(x => x.ContinueConversationAsync(
                It.IsAny<ClaimsIdentity>(),
                It.IsAny<ConversationReference>(),
                It.IsAny<AgentCallbackHandler>(),
                CancellationToken.None),
            Times.Once);
        _cardEventPublisherMock.Verify(x => x.PublishCardCreatedAsync("uid", It.IsAny<string>(), "WelcomeCard", false, CancellationToken.None), Times.Once);
    }

    [TestMethod]
    public void GetConversationReference_ReturnsExpectedReference()
    {
        // Arrange
        var service = CreateService();
        var channelId = "channelId";

        // Act
        var result = typeof(CardManagerService)
            .GetMethod("GetConversationReference", BindingFlags.NonPublic | BindingFlags.Instance)!
            .Invoke(service, new object[] { channelId }) as ConversationReference;

        // Assert
        Assert.IsNotNull(result);
        Assert.AreEqual("msteams", result.ChannelId);
        Assert.AreEqual("https://smba.trafficmanager.net/emea/tenant-id", result.ServiceUrl);
        Assert.AreEqual(channelId, result.Conversation.Id);
        Assert.AreEqual(channelId, result.ActivityId);
    }

    [TestMethod]
    public async Task BasicCreateCardFromTemplateAsyncTest()
    {
        var model = new LogicAppErrorModel
        {
            FailedJobId = "job-1",
            TimeStamp = "01-01-1960",
            ObjectType = "test",
            ErrorMessage = "This request is not authorized to perform this operation using this permission.\\nRequestId:e4669c49-a002-0049-449a-17061a000000\\nTime:2025-08-27T21:34:16.5796961Z\",\"This request is not authorized to perform this operation using this permission.\\nRequestId:77c89d5a-9002-0042-359a-17fd71000000\\nTime:2025-08-27T21:34:18.5359065Z",
            UniqueId = "unique"
        };
        // Arrange
        var service = CreateService();
        var result = await service.CreateCardFromTemplateAsync("LogicAppError.json", null, model, string.Empty, string.Empty, string.Empty, CancellationToken.None);
        // Assert
        Assert.IsNotEmpty(result);
        var item = AdaptiveCard.FromJson(result).Card;
        Assert.IsNotNull(item.Body);
        // 5 template items remain (the rest are removed) plus the hidden footer block added by the service
        Assert.HasCount(6, item.Body);
        foreach (var element in item.Body)
        {
            switch (element)
            {
                case AdaptiveTextBlock textBlock:
                    Assert.DoesNotContain("{{", textBlock.Text, "No template string should be found!, found: {0}", textBlock.Text);
                    Assert.DoesNotContain("}}", textBlock.Text, "No template string should be found!, found: {0}", textBlock.Text);
                    break;
                case AdaptiveFactSet adaptiveSet:
                {
                    foreach (var fact in adaptiveSet.Facts)
                    {
                        Assert.DoesNotContain("{{", fact.Value, "No template string should be found!, found: {0}", fact.Value);
                        Assert.DoesNotContain("}}", fact.Value, "No template string should be found!, found: {0}", fact.Value);
                    }

                    break;
                }
            }
        }
    }

    [TestMethod]
    public void GetConversationReference_PopulatesAllIdsRequiredByTheAgentsSdk()
    {
        // Arrange
        var service = CreateService();
        var method = typeof(CardManagerService).GetMethod("GetConversationReference", BindingFlags.NonPublic | BindingFlags.Instance);

        // Act
        var reference = (ConversationReference)method!.Invoke(service, ["channel-id"])!;

        // Assert
        Assert.IsFalse(string.IsNullOrWhiteSpace(reference.ChannelId?.ToString()));
        Assert.IsFalse(string.IsNullOrWhiteSpace(reference.ServiceUrl));
        Assert.IsFalse(string.IsNullOrWhiteSpace(reference.Conversation?.Id));
        Assert.IsFalse(string.IsNullOrWhiteSpace(reference.Agent?.Id));
        Assert.IsFalse(string.IsNullOrWhiteSpace(reference.User?.Id));
    }

    [TestMethod]
    public void ResolveMessageId_ReturnsFallback_WhenCandidateIsMissing()
    {
        // Arrange
        var method = typeof(CardManagerService)
            .GetMethod("ResolveMessageId", BindingFlags.NonPublic | BindingFlags.Static);

        // Act
        var result = method!.Invoke(null, new object?[] { null, "existing-id", "update", "WelcomeCard.json" }) as string;

        // Assert
        Assert.AreEqual("existing-id", result);
    }

    [TestMethod]
    public void ResolveMessageId_Throws_WhenCandidateAndFallbackAreMissing()
    {
        // Arrange
        var method = typeof(CardManagerService)
            .GetMethod("ResolveMessageId", BindingFlags.NonPublic | BindingFlags.Static);

        // Act / Assert
        try
        {
            method!.Invoke(null, new object?[] { null, null, "update", "WelcomeCard.json" });
            Assert.Fail("Expected ResolveMessageId to throw when both candidate and fallback ids are empty.");
        }
        catch (TargetInvocationException ex)
        {
            Assert.IsInstanceOfType<InvalidOperationException>(ex.InnerException);
            Assert.Contains("did not return a valid message id", ex.InnerException!.Message);
        }
    }
}