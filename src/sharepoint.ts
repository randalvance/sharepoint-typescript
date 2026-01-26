import { Client } from '@microsoft/microsoft-graph-client';
import * as fs from 'fs';
import * as path from 'path';
import { AppConfig } from './config';

export class SharePointService {
  private graphClient: Client;
  private config: AppConfig;

  constructor(accessToken: string, config: AppConfig) {
    this.config = config;
    this.graphClient = Client.init({
      authProvider: (done) => {
        done(null, accessToken);
      },
    });
  }

  async downloadFile(): Promise<string> {
    const { siteId, filePath } = this.config.sharepoint;

    console.log(`Looking for file: ${filePath} in site: ${siteId}`);

    // Get the file metadata to retrieve download URL
    const driveItem = await this.graphClient
      .api(`/sites/${siteId}/drive/root:${filePath}`)
      .select('id,name,@microsoft.graph.downloadUrl')
      .get();

    const fileName = driveItem.name;
    const downloadUrl = driveItem['@microsoft.graph.downloadUrl'];

    if (!downloadUrl) {
      throw new Error('Download URL not available for this file');
    }

    console.log(`Downloading: ${fileName}`);

    // Download the file using the pre-authenticated URL
    const response = await fetch(downloadUrl);

    if (!response.ok) {
      throw new Error(`Download failed: ${response.statusText}`);
    }

    const buffer = Buffer.from(await response.arrayBuffer());

    // Ensure download directory exists
    if (!fs.existsSync(this.config.downloadPath)) {
      fs.mkdirSync(this.config.downloadPath, { recursive: true });
    }

    const localPath = path.join(this.config.downloadPath, fileName);
    fs.writeFileSync(localPath, buffer);

    console.log(`File saved to: ${localPath}`);
    return localPath;
  }

  async listFiles(folderPath: string = '/'): Promise<void> {
    const { siteId } = this.config.sharepoint;

    const result = await this.graphClient
      .api(`/sites/${siteId}/drive/root:${folderPath}:/children`)
      .select('id,name,size,lastModifiedDateTime,file,folder')
      .get();

    console.log('\nFiles in folder:');
    for (const item of result.value) {
      const type = item.folder ? '[FOLDER]' : '[FILE]';
      console.log(`  ${type} ${item.name}`);
    }
  }
}
