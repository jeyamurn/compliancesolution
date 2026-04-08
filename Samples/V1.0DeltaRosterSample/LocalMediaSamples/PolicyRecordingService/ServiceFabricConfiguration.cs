namespace PolicyRecordingService
{
    using Microsoft.Graph.Communications.Common.Telemetry;
    using Microsoft.ServiceFabric.Services.Runtime;
    using Microsoft.Skype.Bots.Media;
    using Sample.PolicyRecordingBot.FrontEnd;
    using Sample.PolicyRecordingBot.FrontEnd.Http;
    using System;
    using System.Collections.Generic;
    using System.Fabric;
    using System.Net;
    using System.Security.Cryptography.X509Certificates;

    internal class ServiceFabricConfiguration : IConfiguration, IDisposable
    {
        private readonly StatelessServiceContext context;
        private readonly IGraphLogger logger;

        public ServiceFabricConfiguration(
            StatelessServiceContext context,
            IGraphLogger logger)
        {
            this.context = context;
            this.logger = logger;
            this.LoadConfiguration();
        }

        public string ServiceDnsName { get; private set; }
        public string ServiceCname { get; private set; }
        public IEnumerable<string> CallControlListeningUrls { get; private set; }
        public Uri CallControlBaseUrl { get; private set; }
        public Uri PlaceCallEndpointUrl { get; private set; }
        public MediaPlatformSettings MediaPlatformSettings { get; private set; }
        public string AadAppId { get; private set; }
        public string AadAppSecret { get; private set; }

        public MediaPlatformSettings GetMediaPlatformSettings()
            => this.MediaPlatformSettings;

        private void LoadConfiguration()
        {
            var configPackage = this.context.CodePackageActivationContext
                .GetConfigurationPackageObject("Config");
            var settings = configPackage.Settings
                .Sections["BotConfiguration"].Parameters;

            this.ServiceDnsName = settings["ServiceDNSName"].Value;
            this.ServiceCname = settings["ServiceCNAME"].Value;
            this.AadAppId = settings["AadAppId"].Value;
            this.AadAppSecret = settings["AadAppSecret"].Value;

            var callControlPort = settings["CallControlPublicPort"].Value;
            var mediaPublicPort = settings["MediaPublicPort"].Value;
            var mediaInternalPort = settings["MediaInternalPort"].Value;
            var certThumbprint = settings["CertificateThumbprint"].Value;
            var mediaPublicIP = settings["MediaPublicIPAddress"].Value;

            // Signaling callback URL — Teams posts notifications here
            this.CallControlBaseUrl = new Uri(
                $"https://{this.ServiceCname}:{callControlPort}" +
                $"/{HttpRouteConstants.CallSignalingRoutePrefix}" +
                $"/{HttpRouteConstants.OnNotificationRequestRoute}");

            this.PlaceCallEndpointUrl = new Uri("https://graph.microsoft.com/v1.0");

            // Bot listens on all interfaces on the signaling port
            this.CallControlListeningUrls = new[]
            {
                $"https://+:{callControlPort}/"
            };

            // Validate cert exists before starting
            this.ValidateCertificate(certThumbprint);

            // Media platform settings
            this.MediaPlatformSettings = new MediaPlatformSettings
            {
                ApplicationId = this.AadAppId,
                MediaPlatformInstanceSettings = new MediaPlatformInstanceSettings
                {
                    CertificateThumbprint = certThumbprint,
                    InstancePublicIPAddress = IPAddress.Parse(mediaPublicIP),
                    InstancePublicPort = int.Parse(mediaPublicPort),
                    InstanceInternalPort = int.Parse(mediaInternalPort),
                    ServiceFqdn = this.ServiceCname, // NOT ServiceCname
                }
            };
        }

        private void ValidateCertificate(string thumbprint)
        {
            using var store = new X509Store(StoreName.My, StoreLocation.LocalMachine);
            store.Open(OpenFlags.ReadOnly);
            var certs = store.Certificates.Find(
                X509FindType.FindByThumbprint, thumbprint, validOnly: false);
            if (certs.Count != 1)
                throw new InvalidOperationException(
                    $"Certificate {thumbprint} not found in LocalMachine\\My store.");
        }

        public void Dispose() { } // MediaPlatform.Shutdown() belongs in PolicyRecordingService
    }
}