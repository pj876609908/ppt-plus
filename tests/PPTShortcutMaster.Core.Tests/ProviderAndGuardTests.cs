using System;
using System.Collections.Generic;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Providers;
using PPTShortcutMaster.Core.Threading;
using PPTShortcutMaster.Office.Execution;
using PPTShortcutMaster.Office.External;
using Xunit;

namespace PPTShortcutMaster.Tests
{
    /// <summary>2.0 Provider 体系：分派、验证、异常隔离。</summary>
    public class ProviderRegistryTests
    {
        private sealed class FakeProvider : ICommandProvider
        {
            public string ProviderId { get; set; }
            public string DisplayName { get { return "假 Provider"; } }
            public int ExecuteCount;
            public bool ValidationOk = true;
            public string ValidationMessage = string.Empty;
            public bool ThrowOnExecute;

            public bool CanHandle(CommandDefinition command)
            {
                return command != null && command.ProviderId == ProviderId;
            }

            public CommandValidationResult Validate(CommandDefinition command, CommandContext context)
            {
                return ValidationOk
                    ? CommandValidationResult.Valid()
                    : CommandValidationResult.Invalid(ValidationMessage);
            }

            public CommandExecutionResult Execute(CommandDefinition command, CommandContext context)
            {
                ExecuteCount++;
                if (ThrowOnExecute) throw new InvalidOperationException("boom");
                return CommandExecutionResult.Ok(command.Id, ProviderId, "ok");
            }
        }

        private static CommandDefinition Command(string id, string providerId)
        {
            CommandDefinition c = new CommandDefinition(id);
            c.ProviderId = providerId;
            c.Availability = Availability.Verified;
            c.AllowedContexts = ContextMask.Any;
            return c;
        }

        [Fact]
        public void Execute_DispatchesToProviderMatchingProviderId()
        {
            ProviderRegistry registry = new ProviderRegistry();
            FakeProvider a = new FakeProvider { ProviderId = "a" };
            FakeProvider b = new FakeProvider { ProviderId = "b" };
            registry.Register(a);
            registry.Register(b);

            CommandExecutionResult r = registry.Execute(Command("x", "b"), CommandContext.Unknown);

            Assert.True(r.Success);
            Assert.Equal("b", r.ProviderId);
            Assert.Equal(0, a.ExecuteCount);
            Assert.Equal(1, b.ExecuteCount);
        }

        [Fact]
        public void Execute_ValidationFailure_PreventsExecution()
        {
            ProviderRegistry registry = new ProviderRegistry();
            FakeProvider p = new FakeProvider { ProviderId = "a", ValidationOk = false, ValidationMessage = "缺少对象" };
            registry.Register(p);

            CommandExecutionResult r = registry.Execute(Command("x", "a"), CommandContext.Unknown);

            Assert.False(r.Success);
            Assert.Contains("缺少对象", r.Message);
            Assert.Equal(0, p.ExecuteCount);
        }

        [Fact]
        public void Execute_ProviderException_IsIsolatedAndReturnedAsFailure()
        {
            ProviderRegistry registry = new ProviderRegistry();
            FakeProvider p = new FakeProvider { ProviderId = "a", ThrowOnExecute = true };
            registry.Register(p);

            CommandExecutionResult r = registry.Execute(Command("x", "a"), CommandContext.Unknown);

            Assert.False(r.Success);
            Assert.Contains("boom", r.Message);
            Assert.Equal("InvalidOperationException", r.FailureKind);
        }

        [Fact]
        public void Execute_NoProvider_ReportsClearReason()
        {
            ProviderRegistry registry = new ProviderRegistry();
            CommandExecutionResult r = registry.Execute(Command("x", "missing"), CommandContext.Unknown);
            Assert.False(r.Success);
            Assert.Contains("找不到能执行该命令的 Provider", r.Message);
        }

        [Fact]
        public void CommandDefinition_OldConfigWithoutProvider_DerivesProviderFromExecutionType()
        {
            CommandDefinition mso = new CommandDefinition("a");
            mso.ExecutionType = ExecutionType.Mso;
            Assert.Equal(CommandProviders.Office, mso.EffectiveProviderId);

            CommandDefinition qat = new CommandDefinition("b");
            qat.ExecutionType = ExecutionType.Qat;
            Assert.Equal(CommandProviders.Qat, qat.EffectiveProviderId);

            CommandDefinition com = new CommandDefinition("c");
            com.ExecutionType = ExecutionType.Com;
            Assert.Equal(CommandProviders.Com, com.EffectiveProviderId);

            CommandDefinition custom = new CommandDefinition("d");
            custom.ExecutionType = ExecutionType.Custom;
            Assert.Equal(CommandProviders.Internal, custom.EffectiveProviderId);

            CommandDefinition composite = new CommandDefinition("e");
            composite.ExecutionType = ExecutionType.Composite;
            Assert.Equal(CommandProviders.Composite, composite.EffectiveProviderId);

            CommandDefinition uia = new CommandDefinition("f");
            uia.ExecutionType = ExecutionType.Uia;
            Assert.Equal(CommandProviders.Uia, uia.EffectiveProviderId);
        }

        [Fact]
        public void UiaCommand_IsHandledByUiaProvider()
        {
            CommandDefinition uia = Command("uia", CommandProviders.Uia);
            uia.ExecutionType = ExecutionType.Uia;

            ProviderRegistry providers = new ProviderRegistry();
            providers.Register(new InternalCommandProvider(null));
            providers.Register(new UiaCommandProvider(null));

            Assert.IsType<UiaCommandProvider>(providers.Resolve(uia));
        }

        [Fact]
        public void CompositeProvider_DoesNotOverwriteInternalProvider()
        {
            CommandRegistry registry = new CommandRegistry();
            CommandDefinition interop = Command("interop", CommandProviders.Internal);
            interop.ExecutionType = ExecutionType.Interop;
            registry.AddOrReplace(interop);

            CommandDefinition composite = Command("combo", CommandProviders.Composite);
            composite.ExecutionType = ExecutionType.Composite;
            composite.SubCommands = new List<string> { "interop" };
            registry.AddOrReplace(composite);

            ProviderRegistry providers = new ProviderRegistry();
            providers.Register(new InternalCommandProvider(null));
            providers.Register(new CompositeCommandProvider(registry, id => null));

            Assert.IsType<InternalCommandProvider>(providers.Resolve(interop));
            Assert.IsType<CompositeCommandProvider>(providers.Resolve(composite));
        }
    }

    /// <summary>QAT 防递归闸门与 KeyTip 映射。</summary>
    public class SyntheticInputGuardTests
    {
        [Fact]
        public void Guard_BlocksReentryUntilExit()
        {
            SyntheticInputGuard guard = new SyntheticInputGuard();
            Assert.False(guard.IsActive);

            Assert.True(guard.TryEnter("first", 1000));
            Assert.True(guard.IsActive);
            Assert.False(guard.TryEnter("second", 1000));
            Assert.Equal(1L, guard.EnterCount);

            guard.Exit();
            Assert.False(guard.IsActive);
            Assert.True(guard.TryEnter("third", 1000));
        }

        [Fact]
        public void Guard_ExpiresAutomatically_SoItCannotLockKeyboardForever()
        {
            SyntheticInputGuard guard = new SyntheticInputGuard();
            Assert.True(guard.TryEnter("short", SyntheticInputGuard.MinTimeoutMs));
            System.Threading.Thread.Sleep(SyntheticInputGuard.MinTimeoutMs + 120);

            Assert.False(guard.IsActive);
            Assert.Equal(QatExecutionState.TimedOut, guard.State);
            Assert.Equal(1L, guard.TimeoutCount);

            // 超时后允许新的模拟输入
            Assert.True(guard.TryEnter("next", 1000));
        }

        [Fact]
        public void Guard_Abort_ClosesGate()
        {
            SyntheticInputGuard guard = new SyntheticInputGuard();
            guard.TryEnter("x", 1000);
            guard.Abort();
            Assert.False(guard.IsActive);
            Assert.Equal(QatExecutionState.Aborted, guard.State);
        }

        [Theory]
        [InlineData('A', 0x41)]
        [InlineData('z', 0x5A)]
        [InlineData('7', 0x37)]
        [InlineData('-', 0xBD)]
        public void QatInputSimulator_MapsKeyTipCharacters(char c, int expectedVk)
        {
            Assert.Equal((ushort)expectedVk, QatInputSimulator.CharToVirtualKey(c));
        }

        [Fact]
        public void QatInputSimulator_RejectsUnmappableCharacter()
        {
            Assert.Equal((ushort)0, QatInputSimulator.CharToVirtualKey('?'));
        }

        [Theory]
        [InlineData("", false)]
        [InlineData("  ", false)]
        [InlineData("Q", true)]
        [InlineData("q2", true)]
        [InlineData("Q-2", true)]
        [InlineData("Q?", false)]
        [InlineData("ABCDEFG", false)]
        public void QatKeyTip_Validation(string keyTip, bool expected)
        {
            string reason;
            Assert.Equal(expected, QatCommandConfig.IsValidKeyTip(keyTip, out reason));
        }
    }
}
