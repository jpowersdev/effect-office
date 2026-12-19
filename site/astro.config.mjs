import starlight from "@astrojs/starlight"
import { defineConfig } from "astro/config"
import { officeFluentDark, officeFluentLight } from "./src/themes/office-fluent.mjs"

export default defineConfig({
  site: "https://jpowersdev.github.io",
  base: "/effect-office",
  integrations: [
    starlight({
      title: "effect-office",
      description:
        "Create, read, edit, and convert Word, Excel, PowerPoint, PDF, Markdown, EPUB, OpenDocument, iCalendar, vCard, and email files with Effect.",
      favicon: "/favicon.svg",
      logo: { src: "../assets/logo.svg" },
      head: [
        {
          tag: "meta",
          attrs: {
            property: "og:image",
            content: "https://jpowersdev.github.io/effect-office/social-preview.png"
          }
        },
        {
          tag: "meta",
          attrs: {
            property: "og:image:alt",
            content: "effect-office — Create, read, edit, and convert Office, PDF, Markdown, EPUB, and email files with Effect"
          }
        },
        {
          tag: "meta",
          attrs: {
            name: "twitter:card",
            content: "summary_large_image"
          }
        },
        {
          tag: "meta",
          attrs: {
            name: "twitter:image",
            content: "https://jpowersdev.github.io/effect-office/social-preview.png"
          }
        }
      ],
      customCss: ["./src/styles/theme.css"],
      expressiveCode: {
        themes: [officeFluentDark, officeFluentLight],
        styleOverrides: {
          borderRadius: "0.625rem"
        }
      },
      components: {
        SiteTitle: "./src/components/SiteTitle.astro",
        Header: "./src/components/Header.astro",
        Footer: "./src/components/Footer.astro"
      },
      social: [{ icon: "github", label: "GitHub", href: "https://github.com/jpowersdev/effect-office" }],
      editLink: { baseUrl: "https://github.com/jpowersdev/effect-office/edit/main/site/" },
      sidebar: [
        { label: "Guides", items: ["getting-started", { autogenerate: { directory: "guides" } }] },
        { label: "API reference", items: [{ autogenerate: { directory: "api" } }] }
      ]
    })
  ],
  vite: {
    server: { fs: { allow: [".."] } }
  }
})
