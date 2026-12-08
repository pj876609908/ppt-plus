using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Shortcuts;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>2.0 统一命令模型与外部命令的端到端行为。</summary>
    public class UnifiedCommandModelTests : IDisposable
    {
        private readonly string _root;

        public UnifiedCommandModelTests()
        {
            _root = Path.Combine(Path.GetTempPath(), "pptsm-core2-" + Guid.NewGuid().ToString("N"));
            AppPaths.RootOverride = _root;
        }

        public void Dispose()
        {
            AppPaths.RootOverride = null;
            try { if (Directory.Exists(_root)) Directory.Delete(_root, true); } catch { }
        }

        [Fact]
        public void CommandDefinition_JsonRoundTrip_PreservesTwoPointZeroFields()
        {
            CommandDefinition c = new CommandDefinition("qat.demo");
            c.Name = "演示按钮";
            c.Category = CommandCategories.ThirdPartyQat;
            c.ExecutionType = ExecutionType.Qat;
            c.Source = CommandSource.ThirdParty;
            c.ProviderId = CommandProviders.Qat;
            c.ExternalId = "Y2";
            c.Icon = "HappyFace";
            c.IsEnabled = false;
            c.IsFavorite = true;
            c.Availability = Availability.Conditional;
            c.AllowedContexts = ContextMask.Any;
            c.MinShapeCount = 2;

            CommandDefinition back = CommandDefinition.FromJson(c.ToJson());

            Assert.NotNull(back);
            Assert.Equal(CommandSource.ThirdParty, back.Source);
            Assert.Equal(CommandProviders.Qat, back.ProviderId);
            Assert.Equal("Y2", back.ExternalId);
            Assert.Equal("HappyFace", back.Icon);
            Assert.False(back.IsEnabled);
            Assert.True(back.IsFavorite);
            Assert.True(back.RequiresSelection);
        }

        [Fact]
        public void OldCommandJson_WithoutSource_IsInferredFromExecutionType()
        {
            PPTShortcutMaster.Core.Json.JsonValue root;
            string err;
            Assert.True(PPTShortcutMaster.Core.Json.JsonParser.TryParse(
                "{\"id\":\"copy\",\"executionType\":\"Mso\",\"commandId\":\"Copy\"}", out root, out err), err);

            CommandDefinition c = CommandDefinition.FromJson(root.AsObject());
            Assert.Equal(CommandSource.Office, c.Source);
            Assert.Equal(CommandProviders.Office, c.EffectiveProviderId);
        }

        [Fact]
        public void SaveQatCommand_AddsToRegistryAndCanBeBoundAndMatched()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();

            QatCommandConfig saved = core.SaveQatCommand(new QatCommandConfig
            {
                DisplayName = "第三方测试按钮",
                KeyTip = "Y2",
                ExpectedLabel = "测试按钮",
                Enabled = true
            });
            Assert.False(string.IsNullOrWhiteSpace(saved.CommandId));

            CommandDefinition cmd = core.Commands.Get(saved.CommandId);
            Assert.NotNull(cmd);
            Assert.Equal(CommandSource.ThirdParty, cmd.Source);
            Assert.Equal(CommandProviders.Qat, cmd.EffectiveProviderId);
            Assert.True(cmd.IsBindableByDefault);

            ShortcutBinding binding = new ShortcutBinding
            {
                Key = "Ctrl+Alt+F9",
                Chord = KeyChord.Parse("Ctrl+Alt+F9"),
                CommandId = saved.CommandId,
                Enabled = true
            };
            List<ConflictInfo> conflicts;
            Assert.True(core.ValidateBinding(binding, out conflicts));

            core.AddBinding(binding);
            core.Save();

            // 重新加载后命令与绑定都在
            ApplicationCore reloaded = new ApplicationCore();
            reloaded.Load();
            Assert.NotNull(reloaded.Commands.Get(saved.CommandId));
            Assert.Contains(reloaded.ActiveProfile.Shortcuts, b => b.CommandId == saved.CommandId);
        }

        [Fact]
        public void RemoveExternalCommand_RemovesCommandFromRegistry()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();

            ComCommandConfig saved = core.SaveComCommand(new ComCommandConfig
            {
                DisplayName = "COM 测试",
                ProgId = "Test.Addin",
                MethodName = "Run",
                Enabled = true
            });
            Assert.NotNull(core.Commands.Get(saved.CommandId));

            Assert.True(core.RemoveExternalCommand(saved.CommandId));
            Assert.Null(core.Commands.Get(saved.CommandId));
        }

        [Fact]
        public void Favorites_ArePersistedAndApplied()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();
            string id = core.Commands.All[0].Id;

            core.SetFavorite(id, true);
            Assert.True(core.IsFavorite(id));

            ApplicationCore reloaded = new ApplicationCore();
            reloaded.Load();
            Assert.True(reloaded.IsFavorite(id));
            Assert.True(reloaded.Commands.Get(id).IsFavorite);

            reloaded.SetFavorite(id, false);
            Assert.False(reloaded.IsFavorite(id));
        }

        [Fact]
        public void ValidateConfig_ReportsOrphanBindingsWithoutDroppingThem()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();
            core.ActiveProfile.Shortcuts.Add(new ShortcutBinding
            {
                Key = "Ctrl+Alt+F12",
                Chord = KeyChord.Parse("Ctrl+Alt+F12"),
                CommandId = "no.such.command"
            });

            ConfigValidationReport report = core.ValidateConfig();
            Assert.Contains(report.Warnings, w => w.Contains("no.such.command"));

            // 校验不能删除用户配置
            Assert.Contains(core.ActiveProfile.Shortcuts, b => b.CommandId == "no.such.command");
        }

        [Fact]
        public void ExternalCommandsFile_IsSeededOnFreshInstall()
        {
            ApplicationCore core = new ApplicationCore();
            core.Load();
            Assert.True(File.Exists(AppPaths.ExternalCommandsFile));
            string text = File.ReadAllText(AppPaths.ExternalCommandsFile);
            Assert.Contains("schemaVersion", text);
        }
    }
}
