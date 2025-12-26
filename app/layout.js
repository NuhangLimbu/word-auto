import './globals.css';

export const metadata = {
  title: 'Ocean Button Page',
  description: 'Next.js Tailwind Ocean Button Example',
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
