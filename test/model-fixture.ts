// A small semantic model in TMSL form (model.bim), as the Fabric REST API's getDefinition returns it, for the model
// tests. Every name is made up.

export const FABRIC = 'https://api.fabric.microsoft.com/v1';

export function sampleBim(): Record<string, unknown> {
  return {
    compatibilityLevel: 1601,
    model: {
      culture: 'en-US',
      defaultPowerBIDataSourceVersion: 'powerBI_V3',
      dataSources: [{ name: 'Warehouse', type: 'structured', connectionDetails: { protocol: 'tds', address: { server: 'db.example.test' } } }],
      expressions: [{ name: 'ServerName', kind: 'm', expression: '"db.example.test" meta [IsParameterQuery=true]' }],
      tables: [
        {
          name: 'Sales',
          columns: [
            { name: 'Amount', dataType: 'decimal', sourceColumn: 'Amount', formatString: '#,##0.00' },
            { name: 'Cost', dataType: 'decimal', sourceColumn: 'Cost' },
            { name: 'CustomerKey', dataType: 'int64', sourceColumn: 'CustomerKey', isHidden: true },
            { name: 'OrderDate', dataType: 'dateTime', sourceColumn: 'OrderDate' },
            { type: 'calculated', name: 'Profit', dataType: 'decimal', expression: "Sales[Amount] - Sales[Cost]" },
          ],
          measures: [
            { name: 'Revenue', expression: 'SUM(Sales[Amount])', formatString: '#,##0' },
            { name: 'Total Cost', expression: ['SUM(', '  Sales[Cost]', ')'] },
            { name: 'Gross Profit', expression: '[Revenue] - [Total Cost]' },
          ],
          partitions: [{ name: 'Sales', mode: 'import', source: { type: 'm', expression: 'let Source = Sql.Database(ServerName, "dw") in Source' } }],
        },
        {
          name: 'Customer',
          columns: [
            { name: 'CustomerKey', dataType: 'int64', sourceColumn: 'CustomerKey' },
            { name: 'Country', dataType: 'string', sourceColumn: 'Country' },
            { name: 'Region', dataType: 'string', sourceColumn: 'Region' },
          ],
          hierarchies: [{ name: 'Geography', levels: [{ name: 'Country', ordinal: 0, column: 'Country' }] }],
          partitions: [{ name: 'Customer', mode: 'import', source: { type: 'm', expression: 'let Source = 1 in Source' } }],
        },
      ],
      relationships: [{ name: 'r1', fromTable: 'Sales', fromColumn: 'CustomerKey', toTable: 'Customer', toColumn: 'CustomerKey' }],
      roles: [
        {
          name: 'Nordic',
          modelPermission: 'read',
          members: [{ memberName: 'someone@example.test' }],
          tablePermissions: [{ name: 'Customer', filterExpression: "Customer[Region] = \"Nordic\"" }],
        },
      ],
      cultures: [{ name: 'da-DK', translations: { model: { name: 'Model', tables: [{ name: 'Sales', measures: [{ name: 'Revenue', translatedCaption: 'Omsætning' }] }] } } }],
    },
  };
}

export function definitionAnswer(bim: Record<string, unknown> = sampleBim()) {
  const part = (path: string, value: unknown) => ({
    path,
    payload: Buffer.from(typeof value === 'string' ? value : JSON.stringify(value), 'utf8').toString('base64'),
    payloadType: 'InlineBase64',
  });
  return {
    definition: {
      parts: [part('model.bim', bim), part('definition.pbism', { version: '4.0', settings: {} }), part('.platform', { metadata: { type: 'SemanticModel' } })],
    },
  };
}

/** The model.bim and the paths of the parts sent with an updateDefinition request body. */
export function sentDefinition(body: unknown): { bim: Record<string, unknown>; paths: string[] } {
  const parts = (body as { definition: { parts: Array<{ path: string; payload: string }> } }).definition.parts;
  const bim = parts.find(p => p.path === 'model.bim')!;
  return { bim: JSON.parse(Buffer.from(bim.payload, 'base64').toString('utf8')) as Record<string, unknown>, paths: parts.map(p => p.path) };
}
