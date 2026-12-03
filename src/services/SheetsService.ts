/**
 * @license
 * Copyright 2025 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */

import { google, sheets_v4, drive_v3 } from 'googleapis';
import { createReadStream } from 'node:fs';
import { stat } from 'node:fs/promises';
import * as path from 'node:path';
import { AuthManager } from '../auth/AuthManager';
import { logToFile } from '../utils/logger';
import { extractDocId } from '../utils/IdUtils';
import { gaxiosOptions, mediaUploadOptions } from '../utils/GaxiosConfig';
import { buildDriveSearchQuery, MIME_TYPES } from '../utils/DriveQueryBuilder';

const XLSX_MIME =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export class SheetsService {
  constructor(private authManager: AuthManager) {}

  private async getSheetsClient(): Promise<sheets_v4.Sheets> {
    const auth = await this.authManager.getAuthenticatedClient();
    const options = { ...gaxiosOptions, auth };
    return google.sheets({ version: 'v4', ...options });
  }

  private async getDriveClient(): Promise<drive_v3.Drive> {
    const auth = await this.authManager.getAuthenticatedClient();
    const options = { ...gaxiosOptions, auth };
    return google.drive({ version: 'v3', ...options });
  }

  public getText = async ({
    spreadsheetId,
    format = 'text',
  }: {
    spreadsheetId: string;
    format?: 'text' | 'csv' | 'json';
  }) => {
    logToFile(
      `[SheetsService] Starting getText for spreadsheet: ${spreadsheetId} with format: ${format}`,
    );
    try {
      const id = extractDocId(spreadsheetId) || spreadsheetId;

      const sheets = await this.getSheetsClient();
      // Get spreadsheet metadata
      const spreadsheet = await sheets.spreadsheets.get({
        spreadsheetId: id,
        includeGridData: false,
      });

      let content = '';
      const jsonData: Record<string, any[][]> = {};

      // Add spreadsheet title (except for JSON format)
      if (spreadsheet.data.properties?.title && format !== 'json') {
        content += `Spreadsheet Title: ${spreadsheet.data.properties.title}\n\n`;
      }

      // Get all sheet names
      const sheetNames =
        spreadsheet.data.sheets?.map((sheet) => sheet.properties?.title) || [];

      // Get data from all sheets
      for (const sheetName of sheetNames) {
        if (!sheetName) continue;

        try {
          const response = await sheets.spreadsheets.values.get({
            spreadsheetId: id,
            range: `'${sheetName}'`,
          });

          const values = response.data.values || [];

          if (format === 'json') {
            // Collect data for JSON structure
            jsonData[sheetName] = values;
          } else {
            // Add sheet name as context
            content += `Sheet Name: ${sheetName}\n`;

            if (values.length === 0) {
              content += '(Empty sheet)\n';
            } else {
              // Process each row
              values.forEach((row) => {
                if (format === 'csv') {
                  // Convert to CSV format
                  const csvRow = row
                    .map((cell) => {
                      // Escape quotes and wrap in quotes if contains comma or quotes
                      const cellStr = String(cell || '');
                      if (
                        cellStr.includes(',') ||
                        cellStr.includes('"') ||
                        cellStr.includes('\n')
                      ) {
                        return `"${cellStr.replace(/"/g, '""')}"`;
                      }
                      return cellStr;
                    })
                    .join(',');
                  content += csvRow + '\n';
                } else {
                  // Plain text format with pipe separators for readability
                  content += row.map((cell) => cell || '').join(' | ') + '\n';
                }
              });
            }
            content += '\n';
          }
        } catch (sheetError) {
          logToFile(
            `[SheetsService] Error reading sheet ${sheetName}: ${sheetError}`,
          );
          if (format === 'json') {
            // For JSON format, we'll skip sheets with errors
            logToFile(
              `[SheetsService] Skipping sheet ${sheetName} in JSON output due to error`,
            );
          } else {
            content += `Sheet Name: ${sheetName}\n(Error reading sheet)\n\n`;
          }
        }
      }

      if (format === 'json') {
        // Generate clean JSON output from collected data
        content = JSON.stringify(jsonData, null, 2);
      }

      logToFile(`[SheetsService] Finished getText for spreadsheet: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: content.trim(),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[SheetsService] Error during sheets.getText: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public getRange = async ({
    spreadsheetId,
    range,
  }: {
    spreadsheetId: string;
    range: string;
  }) => {
    logToFile(
      `[SheetsService] Starting getRange for spreadsheet: ${spreadsheetId}, range: ${range}`,
    );
    try {
      const id = extractDocId(spreadsheetId) || spreadsheetId;

      const sheets = await this.getSheetsClient();
      const response = await sheets.spreadsheets.values.get({
        spreadsheetId: id,
        range: range,
      });

      const values = response.data.values || [];

      logToFile(`[SheetsService] Finished getRange for spreadsheet: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              range: response.data.range,
              values: values,
            }),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(
        `[SheetsService] Error during sheets.getRange: ${errorMessage}`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public find = async ({
    query,
    pageToken,
    pageSize = 10,
  }: {
    query: string;
    pageToken?: string;
    pageSize?: number;
  }) => {
    logToFile(
      `[SheetsService] Searching for spreadsheets with query: ${query}`,
    );
    try {
      const q = buildDriveSearchQuery(MIME_TYPES.SPREADSHEET, query);
      logToFile(`[SheetsService] Executing Drive API query: ${q}`);

      const drive = await this.getDriveClient();
      const res = await drive.files.list({
        pageSize: pageSize,
        fields: 'nextPageToken, files(id, name)',
        q: q,
        pageToken: pageToken,
      });

      const files = res.data.files || [];
      const nextPageToken = res.data.nextPageToken;

      logToFile(`[SheetsService] Found ${files.length} spreadsheets.`);

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              files: files,
              nextPageToken: nextPageToken,
            }),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[SheetsService] Error during sheets.find: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public getMetadata = async ({ spreadsheetId }: { spreadsheetId: string }) => {
    logToFile(
      `[SheetsService] Starting getMetadata for spreadsheet: ${spreadsheetId}`,
    );
    try {
      const id = extractDocId(spreadsheetId) || spreadsheetId;

      const sheets = await this.getSheetsClient();
      const spreadsheet = await sheets.spreadsheets.get({
        spreadsheetId: id,
        includeGridData: false,
      });

      const metadata = {
        spreadsheetId: spreadsheet.data.spreadsheetId,
        title: spreadsheet.data.properties?.title,
        sheets: spreadsheet.data.sheets?.map((sheet) => ({
          sheetId: sheet.properties?.sheetId,
          title: sheet.properties?.title,
          index: sheet.properties?.index,
          rowCount: sheet.properties?.gridProperties?.rowCount,
          columnCount: sheet.properties?.gridProperties?.columnCount,
        })),
        locale: spreadsheet.data.properties?.locale,
        timeZone: spreadsheet.data.properties?.timeZone,
      };

      logToFile(`[SheetsService] Finished getMetadata for spreadsheet: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(metadata),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(
        `[SheetsService] Error during sheets.getMetadata: ${errorMessage}`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  /**
   * Uploads a local .xlsx and lets Drive convert it into a native Google
   * Sheet. Formulas, formatting, frozen panes and tabs survive the conversion,
   * which the read-only Sheets scope could not write cell by cell.
   */
  public importXlsx = async ({
    localPath,
    title,
    parentId,
  }: {
    localPath: string;
    title?: string;
    parentId?: string;
  }) => {
    logToFile(`[SheetsService] Importing xlsx from ${localPath}`);
    try {
      const stats = await stat(localPath);
      if (!stats.isFile()) {
        throw new Error(`Not a file: ${localPath}`);
      }
      const drive = await this.getDriveClient();
      const res = await drive.files.create(
        {
          requestBody: {
            name: title || path.basename(localPath, path.extname(localPath)),
            mimeType: MIME_TYPES.SPREADSHEET,
            ...(parentId ? { parents: [parentId] } : {}),
          },
          media: {
            mimeType: XLSX_MIME,
            body: createReadStream(localPath),
          },
          supportsAllDrives: true,
          fields: 'id,name,webViewLink',
        },
        mediaUploadOptions,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              spreadsheetId: res.data.id,
              title: res.data.name,
              url:
                res.data.webViewLink ||
                `https://docs.google.com/spreadsheets/d/${res.data.id}/edit`,
              bytesUploaded: stats.size,
            }),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(
        `[SheetsService] Error during sheets.importXlsx: ${errorMessage}`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  /**
   * Replaces the content of an existing spreadsheet from a local .xlsx while
   * keeping the same file id, so links already shared stay valid.
   *
   * This overwrites every tab. Hand edits made in Sheets are lost, so treat
   * the local builder as the source of truth.
   */
  public updateFromXlsx = async ({
    spreadsheetId,
    localPath,
  }: {
    spreadsheetId: string;
    localPath: string;
  }) => {
    logToFile(`[SheetsService] Replacing ${spreadsheetId} from ${localPath}`);
    try {
      const id = extractDocId(spreadsheetId) || spreadsheetId;
      const stats = await stat(localPath);
      if (!stats.isFile()) {
        throw new Error(`Not a file: ${localPath}`);
      }
      const drive = await this.getDriveClient();
      const res = await drive.files.update(
        {
          fileId: id,
          media: {
            mimeType: XLSX_MIME,
            body: createReadStream(localPath),
          },
          supportsAllDrives: true,
          fields: 'id,name,webViewLink,modifiedTime',
        },
        mediaUploadOptions,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              spreadsheetId: res.data.id,
              title: res.data.name,
              url:
                res.data.webViewLink ||
                `https://docs.google.com/spreadsheets/d/${res.data.id}/edit`,
              modifiedTime: res.data.modifiedTime,
              bytesUploaded: stats.size,
            }),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(
        `[SheetsService] Error during sheets.updateFromXlsx: ${errorMessage}`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };
}
