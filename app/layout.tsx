import type { Metadata } from "next";
import "./globals.css";

const pagesBasePath = process.env.GITHUB_ACTIONS === "true" && process.env.GITHUB_REPOSITORY
  ? `/${process.env.GITHUB_REPOSITORY.split("/")[1]}` : "";

export const metadata: Metadata = {
  title: "Taya Tool",
  description:
    "Excel Pro, Slack and Teams formatters, email templates, and Taya Navi in one place.",
  icons: {
    icon: `${pagesBasePath}/favicon.svg`,
    shortcut: `${pagesBasePath}/favicon.svg`,
  },
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="ja">
      <body>{children}</body>
    </html>
  );
}
