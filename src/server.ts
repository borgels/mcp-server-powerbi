import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { PowerbiClient, type PowerbiClientOptions } from './powerbi/client.js';
import { registerTools } from './tools/powerbi.js';
import { PACKAGE_VERSION } from './version.js';

export interface CreateServerOptions {
  client?: PowerbiClient;
  clientOptions?: PowerbiClientOptions;
}

let defaultClient: PowerbiClient | undefined;

/**
 * Process-wide client built from the environment. Sharing it means the
 * outbound concurrency limit applies across all sessions, also when a server
 * instance is created per HTTP request.
 */
export function getDefaultClient(): PowerbiClient {
  defaultClient ??= new PowerbiClient();
  return defaultClient;
}

export function createServer(options: CreateServerOptions = {}): McpServer {
  const server = new McpServer({
    name: 'powerbi',
    version: PACKAGE_VERSION,
  });

  const client =
    options.client ?? (options.clientOptions ? new PowerbiClient(options.clientOptions) : getDefaultClient());
  registerTools(server, client);

  return server;
}
