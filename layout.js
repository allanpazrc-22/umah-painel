import "./globals.css";

export const metadata = {
  title: "umah · painel da loja",
  description: "Painel financeiro e conselho de gestores da umah — uma maravilha de hambúrguer.",
};

export default function RootLayout({ children }) {
  return (
    <html lang="pt-BR">
      <body>{children}</body>
    </html>
  );
}
