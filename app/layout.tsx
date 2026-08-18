import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "MinuteFlow | 회의록 요약",
  description: "DOCX 전사문을 실무형 회의록으로 정리하는 AI 워크스페이스",
  icons: { icon: "/favicon.svg", shortcut: "/favicon.svg" },
};

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return (
    <html lang="ko">
      <body>{children}</body>
    </html>
  );
}
