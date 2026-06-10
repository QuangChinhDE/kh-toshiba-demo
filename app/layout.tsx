import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Toshiba Excel AI Mapper",
  description: "Excel import and AI column mapping tool"
};

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return (
    <html lang="vi">
      <body>{children}</body>
    </html>
  );
}
