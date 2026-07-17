import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "ثبت تسک‌های روزانه",
  description: "مدیریت و محاسبه ساعت‌های کاری روزانه",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="fa" dir="rtl">
      <body>{children}</body>
    </html>
  );
}
