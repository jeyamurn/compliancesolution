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

    internal class ServiceFabricConfiguration : IConfiguration
    {
        private readonly StatelessServiceContext context;
        private readonly IGraphLogger logger;

        public ServiceFabricConfiguration(StatelessServiceContext context, IGraphLogger logger)
        {
            this.context = context;
            this.logger = logger;
            this.Initialize(GetMediaPlatformSettings());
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
        {
            return MediaPlatformSettings;
        }

        public void Initialize(MediaPlatformSettings mediaPlatformSettings)
        {
            // Read from Settings.xml (Config package) instead of .cscfg
            var configPackage = this.context.CodePackageActivationContext
                                    .GetConfigurationPackageObject("Config");
            var settings = configPackage.Settings.Sections["BotConfiguration"].Parameters;

            this.ServiceDnsName = settings["ServiceDNSName"].Value;
            this.ServiceCname = settings["ServiceCNAME"].Value;
            this.AadAppId = settings["AadAppId"].Value;
            this.AadAppSecret = settings["AadAppSecret"].Value;

            string callControlPort = settings["CallControlPublicPort"].Value;
            string mediaPublicPort = settings["MediaPublicPort"].Value;
            string mediaInternalPort = settings["MediaInternalPort"].Value;
            string certThumbprint = settings["CertificateThumbprint"].Value;

            // Build callback URL (same logic as AzureConfiguration)
            this.CallControlBaseUrl = new Uri(string.Format(
                "https://{0}:{1}/{2}/{3}",
                this.ServiceCname,
                callControlPort,
                HttpRouteConstants.CallSignalingRoutePrefix,
                HttpRouteConstants.OnNotificationRequestRoute));

            this.PlaceCallEndpointUrl = new Uri("https://graph.microsoft.com/v1.0");

            // Build listening URLs
            /* var listenUris = new List<Uri>
             {
                 //new Uri($"https://{this.ServiceDnsName}:{callControlPort}/")
                 new Uri($"https://0.0.0.0:{callControlPort}/")
             };*/

            var listenUris = new List<string>
            {
                $"https://+:{callControlPort}/"
            };
            this.CallControlListeningUrls = listenUris;

            // Load certificate from local machine store (same as before)
            var cert = GetCertificate(certThumbprint);

            this.MediaPlatformSettings = new MediaPlatformSettings()
            {
                MediaPlatformInstanceSettings = new MediaPlatformInstanceSettings()
                {
                    CertificateThumbprint = cert.Thumbprint,
                    InstanceInternalPort = int.Parse(mediaInternalPort),
                    InstancePublicIPAddress = IPAddress.Parse("52.140.63.12"),
                    InstancePublicPort = int.Parse(mediaPublicPort),
                    ServiceFqdn = this.ServiceCname,
                   
                },
                ApplicationId = this.AadAppId,

            };
        }

        public void Dispose() { }

        private X509Certificate2 GetCertificate(string thumbprint)
        {
            var store = new X509Store(StoreName.My, StoreLocation.LocalMachine);
            store.Open(OpenFlags.ReadOnly);
            try
            {
                var certs = store.Certificates.Find(
                    X509FindType.FindByThumbprint, thumbprint, validOnly: false);
                if (certs.Count != 1)
                    throw new Exception($"Certificate with thumbprint {thumbprint} not found.");
                return certs[0];
            }
            finally { store.Close(); }
        }
    }
}
