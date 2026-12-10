// Copyright (c) Microsoft Corporation.
// Licensed under the MIT license.

import { describe, expect, it } from "vitest";
import {
  currentLifecycleEntries,
  lifecycleDigest,
  lifecycleRoots,
} from "./fixtures/lifecycleTemplateFiles";
import baseline from "./fixtures/lifecycleLegacyBaselines.json";

const digests: Record<string, string> = baseline.digests;

describe("Foundry flag-off lifecycle compatibility", () => {
  it.each(lifecycleRoots)(
    "FP-CREATE-01/04: immutable pre-feature lifecycle, infra and env output $key",
    (variant) => {
      const entries = currentLifecycleEntries(variant.relative);
      for (const provider of ["azure", "openai"]) {
        expect(lifecycleDigest(entries, variant.channel, provider)).toBe(
          digests[`${variant.key}:${provider}`]
        );
      }
    }
  );
});
