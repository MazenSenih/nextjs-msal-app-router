import type { Metadata } from "next";
import Link from "next/link";
import type { ReactNode } from "react";
import MyMsalProvider from "@/msal/MyMsalProvider";
import SignOutButton from "@/components/SignOutButton";
import UserAvatar from "@/components/UserAvatar";
import "./globals.css";

export const metadata: Metadata = {
  title: "MSAL + Next.js | Authentication sample",
  description: "A Microsoft identity authentication sample for the Next.js App Router.",
};

export default function RootLayout({ children }: { children: ReactNode }) {
  return (
    <html lang="en">
      <body>
        <a className="skip-link" href="#main-content">Skip to content</a>
        <div className="site-shell">
          <header className="site-header">
            <Link href="/" className="brand" aria-label="MSAL and Next.js home">
              <span className="brand-mark" aria-hidden="true">M</span>
              <span>MSAL <span className="brand-plus">+</span> Next.js</span>
            </Link>
            <span className="sample-label">App Router sample</span>
          </header>
          <main id="main-content" tabIndex={-1}>
            <MyMsalProvider>
              <div className="session-bar">
                <UserAvatar showInfo />
                <SignOutButton />
              </div>
              {children}
            </MyMsalProvider>
          </main>
          <footer className="site-footer">
            Built with Microsoft Authentication Library and Next.js.
          </footer>
        </div>
      </body>
    </html>
  );
}
