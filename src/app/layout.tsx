import type { Metadata } from "next";
import { Inter, Lexend_Deca } from "next/font/google";
import "./globals.css";

const inter = Inter({ subsets: ["latin"], variable: "--font-inter" });
const lexend = Lexend_Deca({
  subsets: ["latin"],
  weight: ["400", "500", "600"],
  variable: "--font-lexend",
});

export const metadata: Metadata = {
  title: "Turnitin AI Writing Check — Quick Submit",
  description:
    "Upload a Word (.docx) document to generate a complete Turnitin-style AI Writing Report PDF.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en" className={`${inter.variable} ${lexend.variable}`}>
      <body className="min-h-screen bg-[#f5f7f9] text-[#191919] antialiased font-sans">
        {children}
      </body>
    </html>
  );
}
