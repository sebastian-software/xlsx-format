import { defineArdoConfig } from "ardo/config";
import pkg from "../package.json" with { type: "json" };

export default defineArdoConfig({
	base: "/xlsx-format/",
	siteUrl: "https://sebastian-software.github.io",
	title: "xlsx-format",
	description:
		"Fast, zero-dependency XLSX reader and writer for TypeScript, Node.js, browsers, and the edge. Promise-based APIs with built-in report styling.",

	navigation: {
		viewTransitions: true,
		speculation: "prefetch",
	},

	seo: {
		llms: {
			includeFull: true,
			pages: true,
		},
		sitemap: true,
		robots: {
			contentSignals: {
				search: true,
				aiInput: true,
			},
		},
		jsonLd: true,
	},

	linkCheck: {
		level: "error",
	},

	markdown: {
		// Code panels are always dark (like the hero editor), so both
		// color schemes highlight with the same dark theme.
		theme: {
			light: "vesper",
			dark: "vesper",
		},
	},

	project: {
		name: pkg.name,
		version: pkg.version,
		homepage: pkg.homepage,
	},

	sidebar: {
		sectionOrder: ["guide", "api-reference"],
	},
	api: {
		entryPoints: ["../src/index.ts"],
		tsconfig: "./tsconfig.api.json",
		out: "api-reference",
		title: "API Reference",
	},
});
