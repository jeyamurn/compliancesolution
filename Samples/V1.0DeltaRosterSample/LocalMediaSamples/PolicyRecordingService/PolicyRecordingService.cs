namespace PolicyRecordingService
{
    using Microsoft.Graph.Communications.Common.Telemetry;
    using Microsoft.ServiceFabric.Services.Communication.Runtime;
    using Microsoft.ServiceFabric.Services.Runtime;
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
            return new ServiceInstanceListener[0]; // HTTP handled by FrontEnd internally
        }

        protected override async Task RunAsync(CancellationToken cancellationToken)
        {
            // ---- replaces OnStart() ----
            ServicePointManager.DefaultConnectionLimit = 12;
            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

            var config = new ServiceFabricConfiguration(this.Context, this.logger);
            Service.Instance.Initialize(config, this.logger);
            Service.Instance.Start();

            this.logger.Info("PolicyRecordingService has started.");

            // ---- replaces Run() ----
            while (!cancellationToken.IsCancellationRequested)
            {
                this.logger.Info("Working");
                await Task.Delay(1000, cancellationToken).ConfigureAwait(false);
            }

            // ---- replaces OnStop() ----
            Service.Instance.Stop();
            this.logger.Info("PolicyRecordingService has stopped.");
        }
    }
}
