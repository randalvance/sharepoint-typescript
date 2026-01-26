import { loadConfig } from './config';
import { AuthService } from './auth';
import { SharePointService } from './sharepoint';

async function main(): Promise<void> {
  console.log('SharePoint File Downloader - Starting...\n');

  try {
    // Load configuration from .env
    const config = loadConfig();
    console.log('Configuration loaded successfully');

    // Authenticate using client credentials
    console.log('Authenticating with Azure AD...');
    const authService = new AuthService(config);
    const accessToken = await authService.getAccessToken();

    // Initialize SharePoint service
    const sharePointService = new SharePointService(accessToken, config);

    // List files in the target folder
    const folderPath =
      config.sharepoint.filePath.split('/').slice(0, -1).join('/') || '/';
    await sharePointService.listFiles(folderPath);

    // Download the specified file
    console.log('\nDownloading file...');
    const downloadedPath = await sharePointService.downloadFile();

    console.log('\nSuccess! File downloaded to:', downloadedPath);
  } catch (error) {
    console.error('\nError:', error instanceof Error ? error.message : error);

    // Log additional details for Graph API errors
    if (error instanceof Error) {
      const graphError = error as any;
      if (graphError.statusCode) {
        console.error('Status:', graphError.statusCode);
      }
      if (graphError.code) {
        console.error('Code:', graphError.code);
      }
    }

    process.exit(1);
  }
}

main();
