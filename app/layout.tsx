/**
 * Root layout dosyası
 *
 * Bu dosyada uygulamanın tüm sayfalarda ortak olacak iskeletini kuruyorum.
 * Fontlar, metadata ve global CSS burada bağlanıyor.
 */

import type { Metadata } from 'next';
import { IBM_Plex_Mono, Sora } from 'next/font/google';
import './globals.css';

const sora = Sora({
  variable: '--font-sora',
  subsets: ['latin'],
});

const ibmPlexMono = IBM_Plex_Mono({
  variable: '--font-plex-mono',
  subsets: ['latin'],
  weight: ['400', '500'],
});

export const metadata: Metadata = {
  title: 'Document Studio | Staj Projesi',
  description:
    'Word, Excel, sunum ve veri formatlarini profesyonel bir arayuzle donustoren web uygulamasi',
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="tr">
      <body className={`${sora.variable} ${ibmPlexMono.variable} antialiased`}>
        {children}
      </body>
    </html>
  );
}
