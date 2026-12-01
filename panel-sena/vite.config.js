import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import tailwindcss from '@tailwindcss/vite'

export default defineConfig({
  plugins: [react(), tailwindcss()],
  resolve: {
    // Esto obliga a que todas las librerías usen el mismo React y evita la pantalla en blanco
    dedupe: ['react', 'react-dom'],
  },
})