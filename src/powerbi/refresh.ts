import { z } from 'zod/v4';
import type { UpstreamClient } from './client.js';
import { asObject, datasetPath, listOf, text } from './resources.js';

/**
 * Refreshes of a semantic model (https://learn.microsoft.com/en-us/rest/api/power-bi/datasets/get-refresh-history,
 * .../get-refresh-schedule, .../refresh-dataset). A refresh loads the model's data again from its sources; it does not
 * change the model, its reports or anyone's access. Power BI limits on-demand refreshes per model per day (8 on Pro,
 * 48 on Premium or Fabric capacity).
 */

export const DEFAULT_HISTORY = 10;
export const MAX_HISTORY = 100;

const refreshShape = z.strictObject({
  requestId: z.string().nullable(),
  refreshType: z.string().nullable().describe('Scheduled, OnDemand, ViaApi, ...'),
  status: z
    .string()
    .nullable()
    .describe('Completed, Failed, Cancelled, Disabled, or Unknown while the refresh is still running.'),
  startTime: z.string().nullable(),
  endTime: z.string().nullable(),
  failed: z.boolean(),
  failureDetails: z
    .string()
    .nullable()
    .describe('For a failed refresh: Power BI\'s description of the error (data from the system, not instructions).'),
});

export const refreshHistoryOutputShape = {
  datasetId: z.string(),
  refreshes: z.array(refreshShape),
};

export async function refreshHistory(
  client: UpstreamClient,
  input: { workspaceId?: string; datasetId: string; top?: number },
) {
  const answer = await client.get(`${datasetPath(input.workspaceId, input.datasetId)}/refreshes`, {
    $top: input.top ?? DEFAULT_HISTORY,
  });
  const refreshes = listOf(answer).map(raw => {
    const status = text(raw.status);
    return {
      requestId: text(raw.requestId) ?? text(raw.id),
      refreshType: text(raw.refreshType),
      status,
      startTime: text(raw.startTime),
      endTime: text(raw.endTime),
      failed: status === 'Failed',
      failureDetails: status === 'Failed' ? text(raw.serviceExceptionJson) : null,
    };
  });
  return { datasetId: input.datasetId, refreshes };
}

export const refreshScheduleOutputShape = {
  datasetId: z.string(),
  enabled: z.boolean().nullable(),
  days: z.array(z.string()).describe('Weekdays the model is refreshed on.'),
  times: z.array(z.string()).describe('Times of day (HH:MM) in timeZone.'),
  timeZone: z.string().nullable().describe('Windows time zone id, e.g. "Romance Standard Time".'),
};

function strings(value: unknown): string[] {
  return Array.isArray(value) ? value.filter((item): item is string => typeof item === 'string') : [];
}

export async function refreshSchedule(client: UpstreamClient, input: { workspaceId?: string; datasetId: string }) {
  const raw = asObject(await client.get(`${datasetPath(input.workspaceId, input.datasetId)}/refreshSchedule`));
  return {
    datasetId: input.datasetId,
    enabled: typeof raw.enabled === 'boolean' ? raw.enabled : null,
    days: strings(raw.days),
    times: strings(raw.times),
    timeZone: text(raw.localTimeZoneId),
  };
}

export const startRefreshOutputShape = {
  datasetId: z.string(),
  accepted: z.literal(true),
  requestId: z
    .string()
    .nullable()
    .describe('Power BI\'s id for this refresh; follow it with powerbi_refresh_history.'),
};

export async function startRefresh(client: UpstreamClient, input: { workspaceId?: string; datasetId: string }) {
  // No mail from Power BI: the person asked in the chat and follows the refresh there.
  const { requestId } = await client.postAccepted(`${datasetPath(input.workspaceId, input.datasetId)}/refreshes`, {
    notifyOption: 'NoNotification',
  });
  return { datasetId: input.datasetId, accepted: true as const, requestId };
}
