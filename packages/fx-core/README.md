# TeamsFx Core

The TeamsFx Core package implements shared capabilities for Microsoft 365 Agents Toolkit IDE Extensions and the CLI through API contracts defined in the [api](/packages/api).

## Requirements

Requires Node.js 22.12.0 or later.

## Publishing through FxCoreClient

`FxCoreClient.publish` runs the selected environment's YAML `publish:` lifecycle
through `FxCore.publishApplication`. Provide `projectPath` and `env`; publishing
actions and output mappings come from the project configuration.

The success value contains `outputs`, the selected environment's persisted
snapshot after publishing, including IDs under the configured output variable
names. Consumers of the former `packagePath` result must update;
`FxCoreClient.package` still returns the ZIP path.
The legacy `FxCore.publishTeamsAppCLIV3` API remains unchanged for callers that
explicitly need Teams package submission. See the
[client publishing contract](../../docs/03-specs/operations/lifecycle/publish-client.md)
for cancellation and error semantics.

For a final ZIP without a toolkit project, use
`client.publishPackage({ packageFile }, { signal })`. It submits the exact
supplied bytes to MOS Builder in tenant scope through `FxCore.publishPackage`.
It does not validate manifests or certificates or request confirmation;
callers own those policies. It returns `{ titleId, appId }` from confirmed
service status, not administrator approval or catalog availability. This API
never runs YAML, loads an environment, rebuilds the package, invokes Graph,
installs personally, shares, or rewrites incremental skills.

Cancellation is cooperative and cannot undo a submitted upload. The API does
not retry uploads; after an interrupted request, transport failure, or malformed
acknowledgement, reconcile the tenant submission before trying again. See the
[project-free submission contract](../../docs/03-specs/operations/lifecycle/publish-client.md#project-free-package-submission).
Existing `publish`, `package`, and legacy publication methods are unchanged.

## Publishing an SPFx-backed application

Projects can opt in to a SharePoint-first publication lifecycle with
`spfx/preparePublication`, the existing `spfx/deploy`, and the existing
`copilotAgent/publish`. Preparation creates separate staged deployment and
application packages and returns their paths without modifying either input.
Pass the staged SPPKG path to the optional `spfx/deploy.packagePath` input and
the staged application ZIP to the ordinary `copilotAgent/publish.appPackagePath`
input. YAML ordering ensures a failed SharePoint deployment prevents the later
app submission. The existing actions retain their normal catalog, retry, and
polling behavior; this flow does not add a journal, hash-bound writes, or
special recovery semantics. See the
[operation contract](../../docs/03-specs/operations/lifecycle/prepare-spfx-publication.md)
and [ADR-0030](../../docs/02-architecture/adr/ADR-0030-prepared-sharepoint-publication.md)
for action inputs and supported boundaries.

For offline packaging, the lean
`@microsoft/teamsfx-core/build/sharepointPackage` entry exports
`assembleSharePointApplicationPackage({ applicationPackage, sharePointPackage })`.
It accepts package `Buffer`s and returns tenant-neutral application ZIP bytes
with source and output hash/identity provenance. It performs bounded local
structural validation only, preserves the literal `{{TENANT_MCP_URL}}` in the
managed runtime URL and every other placeholder the plugin carries, and does not
replace unrelated text; tenant-bound preparation resolves or refuses them.
Connector-only
applications are supported only on manifest versions whose `ToolSource` defines
`plugin` (currently `devPreview`); other versions return
`UnsupportedAgentConnectorManifestVersion`. It does not
authenticate, make network requests, initialize lifecycle services, write
files, or create a journal. The caller owns persistence. Pass the returned ZIP to the YAML preparation action for tenant materialization
and final publication validation; see the linked operation contract for the
boundary between offline assembly and tenant-bound preparation.

## Updating an existing DCR configuration

The opt-in `dcr/update` lifecycle action updates an existing authentication
configuration without producing a replacement configuration ID. See the
[operation contract](../../docs/03-specs/operations/auth/update-dcr.md) for inputs,
examples, automatic update behavior, supported fields, and live-validation
boundaries. Unsupported name and URL inputs are rejected locally rather than
forwarded to the service.

## Data Collection.

The software may collect information about you and your use of the software and send it to Microsoft. Microsoft may use this information to provide services and improve our products and services. You may turn off the telemetry as described in the repository. There are also some features in the software that may enable you and Microsoft to collect data from users of your applications. If you use these features, you must comply with applicable law, including providing appropriate notices to users of your applications together with a copy of Microsoft's privacy statement. Our privacy statement is located at https://go.microsoft.com/fwlink/?LinkID=824704. You can learn more about data collection and use in the help documentation and our privacy statement. Your use of the software operates as your consent to these practices.

Successful MOS sideload and agent publishing operations emit `mos-sideload-end`
with both the original properties and aliases below. Each alias contains the same
value as its original property; platform-side classification and processing are
unchanged by this code.

| Original property | Alias |
| --- | --- |
| `mos-title-id` | `mos-title-identifier` |
| `mos-app-id` | `mos-app-identifier` |

## Code of Conduct

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/). For more information see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

## Contributing

There are many ways in which you can participate in the project, for example:

- [Submit bugs and feature requests](https://github.com/OfficeDev/TeamsFx/issues), and help us verify as they are checked in
- Review [source code changes](https://github.com/OfficeDev/TeamsFx/pulls)

If you are interested in fixing issues and contributing directly to the code base, please see the [Contributing Guide](./CONTRIBUTING.md).

## Reporting Security Issues

**Please do not report security vulnerabilities through public GitHub issues.**

Instead, please report them to the Microsoft Security Response Center (MSRC) at [https://msrc.microsoft.com/create-report](https://msrc.microsoft.com/create-report).

If you prefer to submit without logging in, send email to [secure@microsoft.com](mailto:secure@microsoft.com). If possible, encrypt your message with our PGP key; please download it from the the [Microsoft Security Response Center PGP Key page](https://www.microsoft.com/en-us/msrc/pgp-key-msrc).

You should receive a response within 24 hours. If for some reason you do not, please follow up via email to ensure we received your original message. Additional information can be found at [microsoft.com/msrc](https://www.microsoft.com/msrc).

## Trademarks

This project may contain trademarks or logos for projects, products, or services. Authorized use of Microsoft trademarks or logos is subject to and must follow [Microsoft's Trademark & Brand Guidelines](https://www.microsoft.com/en-us/legal/intellectualproperty/trademarks/usage/general). Use of Microsoft trademarks or logos in modified versions of this project must not cause confusion or imply Microsoft sponsorship. Any use of third-party trademarks or logos are subject to those third-party's policies.

## License

Copyright (c) Microsoft Corporation. All rights reserved.

Licensed under the [MIT](LICENSE.txt) license.
