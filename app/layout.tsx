import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Scale100x ROI Intelligence",
  description: "Interactive franchise ROI dashboard for FreshBrew QSR.",
  other: { "codex-preview": "development" },
};

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return <html lang="en"><body>{children}</body></html>;
}
