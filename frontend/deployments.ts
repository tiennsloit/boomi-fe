// Deploying and undeploying processes in the current environment.
// No screen code. Moved out of index.ts unchanged.

import { executeBoomiRequest, executeBoomiRequestLogged } from "./boomi-api";
import {
  buildDeployedPackageDeleteRequest,
  buildDeployedPackageRequest,
  buildPackagedComponentRequest,
  getBoomiDefaultHeaders,
  getBoomiDeployedPackageUrl
} from "./boomi-requests";
import {
  collectQueryResultValues,
  describeBoomiError,
  describeDeployOutcome,
  extractPackageId
} from "./boomi-replies";
import { deepParse, logInfo, runSequentially } from "./util";
import { state } from "./state";
import type { ConnectionUser } from "./types";

// Packages a component and deploys that package into the environment in one
// step, which is what "redeploy this component" actually takes.
export async function packageAndDeployComponent(
  stepLabel: string,
  componentId: string,
  environmentId: string,
  notes: string,
  pendingMessage: string,
  packageVersion?: string
): Promise<{ packageId: string; deployResult: unknown }> {
  const packageResult: unknown = await executeBoomiRequestLogged(
    `${stepLabel}.package`,
    buildPackagedComponentRequest(componentId, packageVersion),
    pendingMessage
  );
  const packageId = extractPackageId(packageResult);
  logInfo(`${stepLabel}.packaged`, { componentId, packageId, packageVersion: packageVersion || null });

  const deployResult: unknown = await executeBoomiRequestLogged(
    `${stepLabel}.deploy`,
    buildDeployedPackageRequest(environmentId, packageId, notes),
    pendingMessage
  );
  logInfo(`${stepLabel}.deployed`, { componentId, packageId, environmentId, deployResult });
  return { packageId, deployResult };
}

// Process ids actively deployed to the current environment, one
// DeployedPackage query for the whole list (paged with queryMore).
export async function loadDeployedProcessIds(): Promise<Set<string>> {
  const nested: Array<Record<string, unknown>> = [
    { argument: ["true"], operator: "EQUALS", property: "active" },
    { argument: ["process"], operator: "EQUALS", property: "componentType" }
  ];
  if (state.currentEnvironment) {
    nested.push({ argument: [state.currentEnvironment.id], operator: "EQUALS", property: "environmentId" });
  }
  const ids = new Set<string>();
  let result: unknown = await executeBoomiRequest(
    {
      url: `${getBoomiDeployedPackageUrl()}/query`,
      method: "POST",
      contentType: "application/json",
      headers: getBoomiDefaultHeaders("application/json"),
      body: JSON.stringify({ QueryFilter: { expression: { operator: "and", nestedExpression: nested } } }),
      skipHttpError: true,
      outputBody: true
    },
    ""
  );
  for (let page = 0; page < 20; page += 1) {
    const parsed = deepParse(result) as { result?: unknown; queryToken?: unknown } | null;
    if (!parsed || !Array.isArray(parsed.result)) {
      if (page === 0) {
        throw new Error("Unexpected DeployedPackage query response.");
      }
      break;
    }
    collectQueryResultValues(parsed, "componentId").forEach((id) => ids.add(id));
    if (typeof parsed.queryToken !== "string" || !parsed.queryToken) {
      break;
    }
    result = await executeBoomiRequest(
      {
        url: `${getBoomiDeployedPackageUrl()}/queryMore`,
        method: "POST",
        contentType: "text/plain",
        headers: getBoomiDefaultHeaders("application/json"),
        body: parsed.queryToken,
        skipHttpError: true,
        outputBody: true
      },
      ""
    );
  }
  return ids;
}

// Active deployments of one process in the current environment.
export async function findActiveDeploymentIds(processId: string, stepLabel: string): Promise<string[]> {
  const nested: Array<Record<string, unknown>> = [
    { argument: ["true"], operator: "EQUALS", property: "active" },
    { argument: [processId], operator: "EQUALS", property: "componentId" }
  ];
  if (state.currentEnvironment) {
    nested.push({ argument: [state.currentEnvironment.id], operator: "EQUALS", property: "environmentId" });
  }
  const result: unknown = await executeBoomiRequestLogged(
    stepLabel,
    {
      url: `${getBoomiDeployedPackageUrl()}/query`,
      method: "POST",
      contentType: "application/json",
      headers: getBoomiDefaultHeaders("application/json"),
      body: JSON.stringify({ QueryFilter: { expression: { operator: "and", nestedExpression: nested } } }),
      skipHttpError: true,
      outputBody: true
    },
    ""
  );
  const parsed = deepParse(result);
  if (!parsed || !Array.isArray((parsed as { result?: unknown }).result)) {
    throw new Error("Unexpected DeployedPackage query response.");
  }
  return collectQueryResultValues(parsed, "deploymentId");
}

// Returns how many deployments were removed.
export async function undeployProcess(item: { id: string; name: string }): Promise<number> {
  const deploymentIds = await findActiveDeploymentIds(item.id, "undeploy.query");
  logInfo("undeploy.found", { processId: item.id, deploymentIds });
  await runSequentially(deploymentIds, async (deploymentId, index) => {
    const result: unknown = await executeBoomiRequestLogged(
      `undeploy.delete.${index + 1}-of-${deploymentIds.length}`,
      buildDeployedPackageDeleteRequest(deploymentId),
      `Undeploying "${item.name}"...`
    );
    const record = deepParse(result) as { message?: unknown; "@type"?: unknown } | null;
    if (record && record["@type"] === "Error") {
      throw new Error(typeof record.message === "string" ? record.message : "Boomi refused the undeploy.");
    }
  });
  const left = await findActiveDeploymentIds(item.id, "undeploy.verify");
  if (left.length) {
    throw new Error(`Boomi still lists ${left.length} deployment(s) of "${item.name}".`);
  }
  return deploymentIds.length;
}

// Repackages and redeploys the processes that are live in the current
// environment, so they run the connection as it is saved now.
export async function redeployLiveProcesses(
  users: ConnectionUser[],
  onProgress: (message: string) => void
): Promise<{ redeployed: string[]; failed: string[] }> {
  const redeployed: string[] = [];
  const failed: string[] = [];
  const environment = state.currentEnvironment;
  if (!environment || !users.length) {
    return { redeployed, failed };
  }
  const deployed: Set<string> = await loadDeployedProcessIds();
  const live = users.filter((user) => deployed.has(user.id));
  await runSequentially(live, async (user, index) => {
    onProgress(`Redeploying "${user.name}" (${index + 1} of ${live.length})...`);
    try {
      const { deployResult } = await packageAndDeployComponent(
        "shared-connection.redeploy",
        user.id,
        environment.id,
        "Redeployed after the shared template connection was updated",
        ""
      );
      const outcome = describeDeployOutcome(deployResult);
      if (outcome.deployed) {
        redeployed.push(user.name);
      } else {
        failed.push(`"${user.name}"${outcome.message ? ` (${outcome.message})` : ""}`);
      }
    } catch (error: unknown) {
      failed.push(`"${user.name}" (${describeBoomiError(error)})`);
    }
  });
  logInfo("shared-connection.redeployed", { redeployed, failed });
  return { redeployed, failed };
}
