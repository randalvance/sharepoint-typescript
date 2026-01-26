import {
  ConfidentialClientApplication,
  Configuration,
  AuthenticationResult,
} from '@azure/msal-node';
import { AppConfig } from './config';

export class AuthService {
  private msalClient: ConfidentialClientApplication;
  private readonly scopes = ['https://graph.microsoft.com/.default'];

  constructor(config: AppConfig) {
    const msalConfig: Configuration = {
      auth: {
        clientId: config.azure.clientId,
        authority: `https://login.microsoftonline.com/${config.azure.tenantId}`,
        clientSecret: config.azure.clientSecret,
      },
    };

    this.msalClient = new ConfidentialClientApplication(msalConfig);
  }

  async getAccessToken(): Promise<string> {
    const result: AuthenticationResult | null =
      await this.msalClient.acquireTokenByClientCredential({
        scopes: this.scopes,
      });

    if (!result || !result.accessToken) {
      throw new Error('Failed to acquire access token');
    }

    console.log('Successfully acquired access token');
    return result.accessToken;
  }
}
