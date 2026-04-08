namespace PolicyRecordingService
{
    using Microsoft.Graph.Communications.Common.Telemetry;
    using Microsoft.ServiceFabric.Services.Communication.Runtime;
    using Microsoft.ServiceFabric.Services.Runtime;
    using Microsoft.Skype.Bots.Media;
    using Sample.PolicyRecordingBot.FrontEnd;
    using System.Collections.Generic;
    using System.Fabric;
    using System.Net;
    using System.Threading;
    using System.Threading.Tasks;

    public sealed class PolicyRecordingService : StatelessService
    {
        private readonly IGraphLogger logger;

        public PolicyRecordingService(StatelessServiceContext context)
            : base(context)
        {
            this.logger = new GraphLogger(
                typeof(PolicyRecordingService).Assembly.GetName().Name,
                redirectToTrace: true);
        }

        protected override IEnumerable<ServiceInstanceListener> CreateServiceInstanceListeners()
        {
            // Only register signaling endpoint — media port is owned by media platform
            return new[]
            {
                new ServiceInstanceListener(
                    ctx => new SignalingListener(ctx, "ServiceEndpoint"),
                    "Signaling")
            };
        }

        protected override async Task RunAsync(CancellationToken cancellationToken)
        {
            ServicePointManager.DefaultConnectionLimit = 12;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            var config = new ServiceFabricConfiguration(this.Context, this.logger);
            Service.Instance.Initialize(config, this.logger);
            Service.Instance.Start();
            this.logger.Info("PolicyRecordingService has started.");

            while (!cancellationToken.IsCancellationRequested)
            {
                this.logger.Info("Working");
                await Task.Delay(1000, cancellationToken).ConfigureAwait(false);
            }

            Service.Instance.Stop();

            // Shut down media platform only when service stops
            try { MediaPlatform.Shutdown(); } catch { }

            this.logger.Info("PolicyRecordingService has stopped.");
        }

        private class SignalingListener : ICommunicationListener
        {
            private readonly StatelessServiceContext context;
            private readonly string endpointName;

            public SignalingListener(StatelessServiceContext context, string endpointName)
            {
                this.context = context;
                this.endpointName = endpointName;
            }

            public Task<string> OpenAsync(CancellationToken cancellationToken)
            {
                var endpoint = this.context.CodePackageActivationContext
                    .GetEndpoint(this.endpointName);
                return Task.FromResult($"https://+:{endpoint.Port}/");
            }

            public Task CloseAsync(CancellationToken cancellationToken)
                => Task.CompletedTask;

            public void Abort() { }
        }
    }
}