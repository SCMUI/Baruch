import type { Metadata } from 'next';
import './globals.css';
export const metadata: Metadata = { title: 'Baruch | SCM UI Reports', description: 'Reporting and coordination for Student Christian Movement, University of Ibadan.' };
export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) { return <html lang="en"><body>{children}</body></html>; }
