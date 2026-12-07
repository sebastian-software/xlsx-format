# Changelog

## [2.5.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.6...xlsx-format-v2.5.0) (2026-12-07)


### Features

* add opt-in VBA project rejection ([#158](https://github.com/sebastian-software/xlsx-format/issues/158)) ([dfb95bc](https://github.com/sebastian-software/xlsx-format/commit/dfb95bc9c2488416e58139c1b1c42f66a25d1201))


### Bug Fixes

* harden spreadsheet processing and npm publishing ([#156](https://github.com/sebastian-software/xlsx-format/issues/156)) ([8cd929e](https://github.com/sebastian-software/xlsx-format/commit/8cd929ea2cc61fcee65d7670ae6783cea78dff75))
* preserve workbook data and cell display on export ([#157](https://github.com/sebastian-software/xlsx-format/issues/157)) ([09c38ed](https://github.com/sebastian-software/xlsx-format/commit/09c38eda1b321cd616415406da00963bb99ab70b))


### Performance

* speed up XLSX read/write 2x-4.8x and refresh docs on Ardo 6.9 ([#159](https://github.com/sebastian-software/xlsx-format/issues/159)) ([386054b](https://github.com/sebastian-software/xlsx-format/commit/386054b4955d315106a0c07d07a367a0ddf66828))


### Documentation

* migrate the site to Ardo 6.6 ([#147](https://github.com/sebastian-software/xlsx-format/issues/147)) ([23d3c97](https://github.com/sebastian-software/xlsx-format/commit/23d3c970c125d7b171935fa097998710c5f104e9))

## [2.4.6](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.5...xlsx-format-v2.4.6) (2026-11-10)


### Bug Fixes

* preserve local wall-clock worksheet dates ([#146](https://github.com/sebastian-software/xlsx-format/issues/146)) ([822faa0](https://github.com/sebastian-software/xlsx-format/commit/822faa006b2384e571beb54b64dc5b85dff56331))


### Documentation

* compose the README with mdtheme and Sebastian-Theme ([#142](https://github.com/sebastian-software/xlsx-format/issues/142)) ([baf4978](https://github.com/sebastian-software/xlsx-format/commit/baf4978421a441fa8034527c5737a491930d7344))

## [2.4.5](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.4...xlsx-format-v2.4.5) (2026-09-08)


### Bug Fixes

* enforce worksheet resource budgets ([#138](https://github.com/sebastian-software/xlsx-format/issues/138)) ([b06e6c9](https://github.com/sebastian-software/xlsx-format/commit/b06e6c9185dbf7a480e047392f7290ab7b091902))
* make read and write contracts explicit ([#136](https://github.com/sebastian-software/xlsx-format/issues/136)) ([7f8e056](https://github.com/sebastian-software/xlsx-format/commit/7f8e056e191db2c23225deb795667889a05d5d88))
* preserve cell comments in XLSX roundtrips ([#141](https://github.com/sebastian-software/xlsx-format/issues/141)) ([ef9b6ca](https://github.com/sebastian-software/xlsx-format/commit/ef9b6ca5e2c7d0e2b29e7eed3e227f1fe877d836))

## [2.4.4](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.3...xlsx-format-v2.4.4) (2026-09-08)


### Bug Fixes

* preserve rich strings and wire bookSST ([#137](https://github.com/sebastian-software/xlsx-format/issues/137)) ([4715d03](https://github.com/sebastian-software/xlsx-format/commit/4715d03ac230b65096660c0eacde8159b671d843))
* preserve shared and array formulas ([#129](https://github.com/sebastian-software/xlsx-format/issues/129)) ([d4d259b](https://github.com/sebastian-software/xlsx-format/commit/d4d259ba0f821eadc7e4881c2923a8fbf7dc8292))
* preserve XLSX errors and worksheet layout metadata ([#134](https://github.com/sebastian-software/xlsx-format/issues/134)) ([06921bf](https://github.com/sebastian-software/xlsx-format/commit/06921bf88df8e51d8e9e8270a121aaa1c4fdb588))
* propagate workbook read failures ([#130](https://github.com/sebastian-software/xlsx-format/issues/130)) ([fe81a04](https://github.com/sebastian-software/xlsx-format/commit/fe81a04b8abc3994da5d4be961dee59330a5b8b8))


### Documentation

* align migration and verification guidance ([#131](https://github.com/sebastian-software/xlsx-format/issues/131)) ([f436ab4](https://github.com/sebastian-software/xlsx-format/commit/f436ab435527614841a132b4bbc20a5568a5450a))

## [2.4.3](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.2...xlsx-format-v2.4.3) (2026-09-08)


### Bug Fixes

* **deps:** update actions/setup-node action to v7 ([#132](https://github.com/sebastian-software/xlsx-format/issues/132)) ([0d2e3af](https://github.com/sebastian-software/xlsx-format/commit/0d2e3af79a32eb7e836f5025dc82cd8417638233))
* **deps:** update pnpm to v12 ([#133](https://github.com/sebastian-software/xlsx-format/issues/133)) ([d971f66](https://github.com/sebastian-software/xlsx-format/commit/d971f6630fe997640e98ccff4f51aee70237539a))
* harden workbook authoring helpers ([#123](https://github.com/sebastian-software/xlsx-format/issues/123)) ([19b53d0](https://github.com/sebastian-software/xlsx-format/commit/19b53d0a9b7d819a57698bf54013ede373e54ec5))
* preserve CSV boundaries and formula quoting ([#126](https://github.com/sebastian-software/xlsx-format/issues/126)) ([ad82385](https://github.com/sebastian-software/xlsx-format/commit/ad823855f608d5786799b390e11ad3cda6f55782))
* preserve integer number format output ([#128](https://github.com/sebastian-software/xlsx-format/issues/128)) ([d05244c](https://github.com/sebastian-software/xlsx-format/commit/d05244cf0e922eab6923f88ae905d88f469d8068))
* preserve worksheet date and format semantics ([#125](https://github.com/sebastian-software/xlsx-format/issues/125)) ([ec0ad55](https://github.com/sebastian-software/xlsx-format/commit/ec0ad5574a76747f1c8b075eebecf56745ef4c72))
* preserve XML escape sequences and code points ([#113](https://github.com/sebastian-software/xlsx-format/issues/113)) ([0a065df](https://github.com/sebastian-software/xlsx-format/commit/0a065dfabe467a39918ce17f735fde9d44ac65b9))
* reject unsupported workbook passwords ([#121](https://github.com/sebastian-software/xlsx-format/issues/121)) ([39189c7](https://github.com/sebastian-software/xlsx-format/commit/39189c77c78c7452a3092c5dc263985c04e1026d))
* secure HTML conversion and typed roundtrips ([#127](https://github.com/sebastian-software/xlsx-format/issues/127)) ([ebf38f1](https://github.com/sebastian-software/xlsx-format/commit/ebf38f118ad5d3b761ea7a405be00b2d1c6892f3))

## [2.4.2](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.1...xlsx-format-v2.4.2) (2026-09-08)


### Bug Fixes

* **docs:** align ardo chrome colors ([c3c1e30](https://github.com/sebastian-software/xlsx-format/commit/c3c1e3039ae81c2c8c6a56740c0a54b5ad2fb1eb))
* **docs:** restore API reference pages ([2be5f1b](https://github.com/sebastian-software/xlsx-format/commit/2be5f1b27deed5e6036bb69a2c4956bd64926721))
* **docs:** use ardo github pages build hook ([18a36a6](https://github.com/sebastian-software/xlsx-format/commit/18a36a63bdfc73f499752f03df49c4d4c95daba6))
* preserve Unicode when reading XLSX XML parts ([e555145](https://github.com/sebastian-software/xlsx-format/commit/e5551451e74171261d93570a7f9986e8ee6d2a93))

## [2.4.1](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.4.0...xlsx-format-v2.4.1) (2026-07-07)


### Bug Fixes

* **api:** keep CSV ISO datetimes timezone-stable ([7e17033](https://github.com/sebastian-software/xlsx-format/commit/7e17033e172497b165e7d7db1e64f4798413a1a1))

## [2.4.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.3.4...xlsx-format-v2.4.0) (2026-07-07)


### Features

* **api:** add ISO date output for worksheet exports ([b5ab26e](https://github.com/sebastian-software/xlsx-format/commit/b5ab26efeebc4dd43d7ff73523626e9d99758bee))


### Bug Fixes

* **api:** preserve date output semantics ([019aa36](https://github.com/sebastian-software/xlsx-format/commit/019aa36deca8a99c35240d503811019cb5b77aa4))

## [2.3.4](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.3.3...xlsx-format-v2.3.4) (2026-07-07)


### Bug Fixes

* preserve positions after self-closing cells ([f16f6f1](https://github.com/sebastian-software/xlsx-format/commit/f16f6f191edde447fe786b90a323e023f2bec76a))


### Refactoring

* **lint:** address low-count shared config rules ([2b5eec5](https://github.com/sebastian-software/xlsx-format/commit/2b5eec5f7857684f0992a8ec84bba30a66c7c9f3))
* **lint:** scope deferred rules and tighten tests ([3a409e9](https://github.com/sebastian-software/xlsx-format/commit/3a409e9ecfeaa24758563c142bcf956429d12e72))

## [2.3.3](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.3.2...xlsx-format-v2.3.3) (2026-06-18)


### Bug Fixes

* trigger release ([5fa2e76](https://github.com/sebastian-software/xlsx-format/commit/5fa2e7686b249a5d562c25d6d97610696791dc6c))
* updated pnpm ([4fecfbe](https://github.com/sebastian-software/xlsx-format/commit/4fecfbe41996cd95aab4960468176944d8d73524))

## [2.3.2](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.3.1...xlsx-format-v2.3.2) (2026-06-18)


### Bug Fixes

* **docs:** retint ardo neutrals off the magenta brand hue ([1462ae6](https://github.com/sebastian-software/xlsx-format/commit/1462ae65e8c915051a2cc008f0f5bc14d4a49a53))

## [2.3.1](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.3.0...xlsx-format-v2.3.1) (2026-06-18)


### Bug Fixes

* **docs:** avoid duplicate api sidebar active state ([93202c0](https://github.com/sebastian-software/xlsx-format/commit/93202c08e91f972dfcebe3158851b0fa70b16a08))
* **docs:** neutralize ardo footer surface ([1aea064](https://github.com/sebastian-software/xlsx-format/commit/1aea0648187b2f89dfd2ea8c51ea53701865405e))
* **docs:** normalize ardo sidebar and theme ([f736f68](https://github.com/sebastian-software/xlsx-format/commit/f736f68f8c1eed83b4686e21306daaf4a39964f4))
* **docs:** restore ardo navigation and home features ([da3c8ae](https://github.com/sebastian-software/xlsx-format/commit/da3c8aee6aa3c9f63798dea669e662b8da312f4f))


### Documentation

* overhaul homepage ([a29c2fe](https://github.com/sebastian-software/xlsx-format/commit/a29c2fec3d0b3d8be21a75cab711e480c347ab7f))
* redesign homepage with a spreadsheet-native visual system ([cdbac41](https://github.com/sebastian-software/xlsx-format/commit/cdbac41adb9ac57a7caf4ae3053535267efa556c))

## [2.3.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.2.0...xlsx-format-v2.3.0) (2026-06-18)


### Features

* secure export protections by default ([#48](https://github.com/sebastian-software/xlsx-format/issues/48)) ([7f87c60](https://github.com/sebastian-software/xlsx-format/commit/7f87c603e928aedf34995dfd5f82413b79753304))

## [2.2.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.1.1...xlsx-format-v2.2.0) (2026-06-16)


### Features

* **api:** add typed error codes ([#46](https://github.com/sebastian-software/xlsx-format/issues/46)) ([f203e6d](https://github.com/sebastian-software/xlsx-format/commit/f203e6dae1b264ef0261b418def90861a662c977))


### Bug Fixes

* **pkg:** expose package metadata ([#44](https://github.com/sebastian-software/xlsx-format/issues/44)) ([940fa59](https://github.com/sebastian-software/xlsx-format/commit/940fa5916bf3a1a50aceeab567cf4b86caeae710))


### Documentation

* **readme:** add security section ([#45](https://github.com/sebastian-software/xlsx-format/issues/45)) ([99973aa](https://github.com/sebastian-software/xlsx-format/commit/99973aaad8329ebcb174ecc77307995f05ee6979))

## [2.1.1](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.1.0...xlsx-format-v2.1.1) (2026-06-13)


### Bug Fixes

* add XML parser safety limits ([4c94073](https://github.com/sebastian-software/xlsx-format/commit/4c9407363de4ff15ccabae8449dab893a3a6ce52)), closes [#25](https://github.com/sebastian-software/xlsx-format/issues/25)

## [2.1.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v2.0.0...xlsx-format-v2.1.0) (2026-06-12)


### Features

* add styled xlsx report writing ([d24aa64](https://github.com/sebastian-software/xlsx-format/commit/d24aa64c6e08d38dbaf96ee9216505c8a546a934))
* **api:** add sheetToArray and typed cell helpers ([ef1b2c8](https://github.com/sebastian-software/xlsx-format/commit/ef1b2c8fa8314630368d96c3148de854ca4978eb))


### Bug Fixes

* **api:** harden spreadsheet exports against malicious data ([1fbce35](https://github.com/sebastian-software/xlsx-format/commit/1fbce35abef484d2e446265eb865711737e61aed))
* synchronize exported package version ([b38259d](https://github.com/sebastian-software/xlsx-format/commit/b38259d2a79895d0c8423a07b99e87335ceca76b))
* updated Ardo ([dbc0126](https://github.com/sebastian-software/xlsx-format/commit/dbc0126ba5463810c2a6c5745c186c5490a8f90a))
* updated deps ([cba8dd7](https://github.com/sebastian-software/xlsx-format/commit/cba8dd7c0ff310c0826669c4655465ee9b51b440))
* **zip:** harden parsing against malicious archives ([ff2a1d3](https://github.com/sebastian-software/xlsx-format/commit/ff2a1d333188a63c9cf09acaa173085737dc4d08))


### Documentation

* add Sebastian Software branding to README ([68d7661](https://github.com/sebastian-software/xlsx-format/commit/68d7661acf90b70b1e6c8ba40133244f21ac8f2a))
* add Sebastian Software README branding ([e130c84](https://github.com/sebastian-software/xlsx-format/commit/e130c84841cf4d47d941f5e8d3c50c93a9a003bc))
* **security:** add policy and guidance ([3d09f8b](https://github.com/sebastian-software/xlsx-format/commit/3d09f8b9fbebf40113e3c2ef69361f039a96f2f5))

## [2.0.0](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v1.0.2...xlsx-format-v2.0.0) (2026-02-12)


### ⚠ BREAKING CHANGES

* readFile and writeFile are no longer exported. Use `read(await readFile(path))` and `await writeFile(path, await write(wb))` from node:fs/promises instead.

### Features

* remove readFile/writeFile to make library fully platform-agnostic ([d8a0e11](https://github.com/sebastian-software/xlsx-format/commit/d8a0e119fbf2f87766d9ced37356a080a109936f))


### Documentation

* add browser-supported badge to README ([9e1cd48](https://github.com/sebastian-software/xlsx-format/commit/9e1cd48053668f86dd78ab269469577c33b575e5))

## [1.0.2](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v1.0.1...xlsx-format-v1.0.2) (2026-02-12)


### Bug Fixes

* ardo version issues ([0ea9cf9](https://github.com/sebastian-software/xlsx-format/commit/0ea9cf91a9939206491ad8701697b69231310e06))
* read project metadata from root package.json for footer ([a85e081](https://github.com/sebastian-software/xlsx-format/commit/a85e08117f943d96049c835544bc0db1274afd24))
* restore Shiki theme override until ardo vite plugin default is fixed ([a1fa1a5](https://github.com/sebastian-software/xlsx-format/commit/a1fa1a5b45101dba09b552a5a09eb9cede818781))


### Documentation

* add API documentation browser with GitHub Pages deployment ([4d7a033](https://github.com/sebastian-software/xlsx-format/commit/4d7a0332b9c6e00a1e0f93e9cf926f7cfbfbbb77))
* add version display, build timestamp, and sponsor link to footer ([e19b469](https://github.com/sebastian-software/xlsx-format/commit/e19b46921a7eb73295810d1044e4a7f772ed9c0f))
* overhaul documentation site with real content and Blue Steel theme ([e83ec4e](https://github.com/sebastian-software/xlsx-format/commit/e83ec4e9b2f1cc71a34f279b1286d28b341d5ac3))

## [1.0.1](https://github.com/sebastian-software/xlsx-format/compare/xlsx-format-v1.0.0...xlsx-format-v1.0.1) (2026-02-11)


### Bug Fixes

* exclude __fixtures__ from coverage measurement ([a0efe16](https://github.com/sebastian-software/xlsx-format/commit/a0efe1647832a40bce7e612e3d85e96d063a6ce8))


### Refactoring

* co-locate tests next to source files and fix lint/formatting ([84d96d9](https://github.com/sebastian-software/xlsx-format/commit/84d96d9c0835a2f33eafd2a5f46d87b5c422f276))


### Documentation

* add feature support table to README ([d26a69b](https://github.com/sebastian-software/xlsx-format/commit/d26a69baa192776ee9f3ea1e14a14c5528791cd9))
* add test coverage row to comparison table ([7a1054f](https://github.com/sebastian-software/xlsx-format/commit/7a1054f923173ca483d12865e17467e18deefc30))
* rewrite README with sharper copy and better structure ([5fcd852](https://github.com/sebastian-software/xlsx-format/commit/5fcd852d7d3746902ff4b7a69c5ab15a9cc5c454))
