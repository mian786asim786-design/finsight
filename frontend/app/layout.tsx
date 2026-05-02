import './globals.css';
import type { Metadata } from 'next';

export const metadata: Metadata = {
  title: 'FinSight Expert - Senior Finance Intelligence',
  description: 'Local-first senior finance reporting dashboard for uploaded accounting exports'
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
