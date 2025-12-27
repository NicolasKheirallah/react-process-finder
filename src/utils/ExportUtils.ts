import { IProcess } from '../models/IProcess';

/**
 * Utility class for exporting process data to various formats
 */
export class ExportUtils {
  /**
   * Export processes to CSV format
   */
  public static exportToCSV(processes: IProcess[], filename: string = 'processes.csv'): void {
    const headers = [
      'ID',
      'Title',
      'Category',
      'Summary',
      'Owner',
      'Owner Email',
      'Status',
      'Keywords',
      'Last Reviewed',
      'Uses Per Month',
      'Is Featured'
    ];

    const rows = processes.map(p => [
      p.id.toString(),
      `"${p.title.replace(/"/g, '""')}"`,
      p.category,
      `"${p.summary.replace(/"/g, '""')}"`,
      p.owner.name || p.owner.title,
      p.owner.email,
      p.status,
      `"${p.keywords.join(', ')}"`,
      p.lastReviewedDate ? p.lastReviewedDate.toLocaleDateString() : 'N/A',
      p.usesPerMonth?.toString() || 'N/A',
      p.isFeatured ? 'Yes' : 'No'
    ]);

    const csvContent = [headers, ...rows]
      .map(row => row.join(','))
      .join('\n');

    this.downloadFile(csvContent, filename, 'text/csv;charset=utf-8;');
  }

  /**
   * Export processes to JSON format
   */
  public static exportToJSON(processes: IProcess[], filename: string = 'processes.json'): void {
    const jsonContent = JSON.stringify(processes, null, 2);
    this.downloadFile(jsonContent, filename, 'application/json;charset=utf-8;');
  }

  /**
   * Print processes to PDF (uses browser print dialog)
   */
  public static printToPDF(processes: IProcess[]): void {
    const printWindow = window.open('', '_blank');
    if (!printWindow) {
      alert('Please allow popups to print');
      return;
    }

    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <title>Process List</title>
        <style>
          @page {
            size: A4;
            margin: 2cm;
          }
          body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            line-height: 1.6;
            color: #333;
            max-width: 100%;
          }
          h1 {
            color: #0078d4;
            border-bottom: 3px solid #0078d4;
            padding-bottom: 10px;
            margin-bottom: 30px;
          }
          .process {
            border: 1px solid #ddd;
            border-radius: 4px;
            padding: 15px;
            margin-bottom: 20px;
            page-break-inside: avoid;
          }
          .process-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 10px;
          }
          .process-title {
            font-size: 18px;
            font-weight: 500;
            color: #0078d4;
            margin: 0;
          }
          .process-category {
            display: inline-block;
            padding: 4px 12px;
            border-radius: 12px;
            font-size: 12px;
            font-weight: 500;
            background-color: #f3f2f1;
            color: #323130;
          }
          .process-summary {
            color: #605e5c;
            margin: 10px 0;
          }
          .process-meta {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 10px;
            margin-top: 10px;
            font-size: 13px;
          }
          .meta-item {
            display: flex;
            align-items: center;
          }
          .meta-label {
            font-weight: 500;
            margin-right: 8px;
            color: #323130;
          }
          .meta-value {
            color: #605e5c;
          }
          .keywords {
            margin-top: 10px;
          }
          .keyword-tag {
            display: inline-block;
            padding: 2px 8px;
            margin: 2px;
            border-radius: 2px;
            background-color: #f3f2f1;
            font-size: 12px;
            color: #323130;
          }
          @media print {
            .no-print {
              display: none;
            }
          }
        </style>
      </head>
      <body>
        <button class="no-print" onclick="window.print()" style="padding: 10px 20px; font-size: 16px; margin-bottom: 20px; cursor: pointer;">
          Print to PDF
        </button>
        <h1>Process Finder - Process List</h1>
        <p class="no-print" style="color: #605e5c; margin-bottom: 30px;">
          Generated on ${new Date().toLocaleString()} | Total Processes: ${processes.length}
        </p>
        ${processes.map(p => `
          <div class="process">
            <div class="process-header">
              <h2 class="process-title">${this.escapeHtml(p.title)}</h2>
              <span class="process-category">${p.category}</span>
            </div>
            <p class="process-summary">${this.escapeHtml(p.summary)}</p>
            <div class="process-meta">
              <div class="meta-item">
                <span class="meta-label">Owner:</span>
                <span class="meta-value">${this.escapeHtml(p.owner.name || p.owner.title)}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">Status:</span>
                <span class="meta-value">${p.status}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">Last Reviewed:</span>
                <span class="meta-value">${p.lastReviewedDate ? p.lastReviewedDate.toLocaleDateString() : 'N/A'}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">Uses/Month:</span>
                <span class="meta-value">${p.usesPerMonth || 'N/A'}</span>
              </div>
            </div>
            ${p.keywords.length > 0 ? `
              <div class="keywords">
                <span class="meta-label">Keywords:</span>
                ${p.keywords.map(kw => `<span class="keyword-tag">${this.escapeHtml(kw)}</span>`).join('')}
              </div>
            ` : ''}
          </div>
        `).join('')}
      </body>
      </html>
    `;

    printWindow.document.write(htmlContent);
    printWindow.document.close();
  }

  /**
   * Helper method to download a file
   */
  private static downloadFile(content: string, filename: string, contentType: string): void {
    const blob = new Blob([content], { type: contentType });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.URL.revokeObjectURL(url);
  }

  /**
   * Escape HTML special characters
   */
  private static escapeHtml(text: string): string {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }
}
