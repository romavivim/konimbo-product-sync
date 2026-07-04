import "./globals.css";

export const metadata = {
  title: "יישור מוצרי קונימבו",
  description: "כלי התאמה, קטגוריות ויצוא למוצרי קונימבו"
};

export default function RootLayout({ children }) {
  return (
    <html lang="he" dir="rtl">
      <body>{children}</body>
    </html>
  );
}
