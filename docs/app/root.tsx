import {
	ArdoFooter,
	ArdoGeneratedSidebar,
	ArdoHeader,
	ArdoHeaderActions,
	ArdoNav,
	ArdoNavLink,
	ArdoRoot,
	ArdoRootLayout,
	ArdoSidebar,
	ArdoSidebarGroup,
	ArdoSidebarLink,
	ArdoSidebarSection,
	ArdoSocialLink,
} from "ardo/ui";
import "./custom.css";
import brandMark from "./brand-mark.svg";

const SITE_THEME = {
	color: 162,
	accent: 79,
	neutral: 172,
	fonts: {
		body: '"Archivo", system-ui, sans-serif',
		heading: '"Archivo", system-ui, sans-serif',
		mono: '"JetBrains Mono", ui-monospace, SFMono-Regular, Menlo, monospace',
	},
} as const;

export function Layout({ children }: { children: React.ReactNode }) {
	return <ArdoRootLayout icon={brandMark}>{children}</ArdoRootLayout>;
}

export default function Root() {
	return (
		<ArdoRoot
			icon={brandMark}
			theme={SITE_THEME}
			pageActions
			lastUpdated={{ enabled: true }}
			editLink={{
				pattern: "https://github.com/sebastian-software/xlsx-format/edit/main/docs/app/routes/:path",
				text: "Edit this page on GitHub",
			}}
		>
			<ArdoHeader logo={brandMark}>
				<ArdoNav>
					<ArdoNavLink to="/guide/getting-started">Guide</ArdoNavLink>
					<ArdoNavLink to="/guide/why-xlsx-format">Benchmarks</ArdoNavLink>
					<ArdoNavLink to="/api-reference">API</ArdoNavLink>
				</ArdoNav>
				<ArdoHeaderActions>
					<ArdoSocialLink
						href="https://www.npmjs.com/package/xlsx-format"
						icon="npm"
						ariaLabel="xlsx-format on npm"
					/>
					<ArdoSocialLink
						href="https://github.com/sebastian-software/xlsx-format"
						icon="github"
						ariaLabel="xlsx-format on GitHub"
					/>
				</ArdoHeaderActions>
			</ArdoHeader>
			<ArdoSidebar>
				<ArdoSidebarSection id="guide" label="Guide" to="/guide/getting-started">
					<ArdoSidebarGroup title="Guide" collapsible={false}>
						<ArdoSidebarLink to="/guide/getting-started">Getting Started</ArdoSidebarLink>
						<ArdoSidebarLink to="/guide/styled-workbooks">Styled Workbooks</ArdoSidebarLink>
						<ArdoSidebarLink to="/guide/why-xlsx-format">Why xlsx-format?</ArdoSidebarLink>
						<ArdoSidebarLink to="/guide/migration">Migration from SheetJS</ArdoSidebarLink>
						<ArdoSidebarLink to="/guide/security">Security Considerations</ArdoSidebarLink>
					</ArdoSidebarGroup>
				</ArdoSidebarSection>
				<ArdoSidebarSection id="api-reference" label="API Reference" to="/api-reference">
					<ArdoGeneratedSidebar section="api-reference" />
				</ArdoSidebarSection>
			</ArdoSidebar>
			<ArdoFooter
				sponsor={{ text: "Sebastian Software", link: "https://sebastian-software.com" }}
				message="Released under the Apache 2.0 License."
				copyright="Copyright © Sebastian Software GmbH"
			/>
		</ArdoRoot>
	);
}
