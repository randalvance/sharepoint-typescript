import * as dotenv from 'dotenv';
import * as path from 'path';

dotenv.config();

export interface AppConfig {
  azure: {
    tenantId: string;
    clientId: string;
    clientSecret: string;
  };
  sharepoint: {
    siteId: string;
    filePath: string;
  };
  downloadPath: string;
}

function getRequiredEnv(key: string): string {
  const value = process.env[key];
  if (!value) {
    throw new Error(`Missing required environment variable: ${key}`);
  }
  return value;
}

export function loadConfig(): AppConfig {
  return {
    azure: {
      tenantId: getRequiredEnv('AZURE_TENANT_ID'),
      clientId: getRequiredEnv('AZURE_CLIENT_ID'),
      clientSecret: getRequiredEnv('AZURE_CLIENT_SECRET'),
    },
    sharepoint: {
      siteId: getRequiredEnv('SHAREPOINT_SITE_ID'),
      filePath: getRequiredEnv('SHAREPOINT_FILE_PATH'),
    },
    downloadPath: path.resolve(process.env.DOWNLOAD_PATH || './downloads'),
  };
}
