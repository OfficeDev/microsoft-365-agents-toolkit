// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { validateFoundryEnvironmentValue } from "../../question/foundry";
import { Validator } from "../collectInputs/collectInputs";

export const foundryProjectEndpointValidator: Validator = (value) =>
  validateFoundryEnvironmentValue("FOUNDRY_PROJECT_ENDPOINT", value, true);

export const foundryDeploymentNameValidator: Validator = (value) =>
  validateFoundryEnvironmentValue("FOUNDRY_MODEL_DEPLOYMENT_NAME", value, true);
