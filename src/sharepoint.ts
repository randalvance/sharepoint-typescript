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

    // Get the file metadata
    const driveItem = await this.graphClient
      .api(`/sites/${siteId}/drive/root:${filePath}`)
      .select('id,name')
      .get();

    const fileName = driveItem.name;
    console.log(`Downloading: ${fileName}`);

    // Download file content directly using the /content endpoint
    const response = await this.graphClient
      .api(`/sites/${siteId}/drive/root:${filePath}:/content`)
      .responseType('arraybuffer' as any)
      .get();

    const buffer = Buffer.from(response);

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
