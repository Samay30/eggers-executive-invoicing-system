/** @type {import('next').NextConfig} */
const nextConfig = {
  // Expose AUTH_JWT_SECRET to the Edge middleware runtime.
  // The `env` block makes server-only env vars available in middleware
  // WITHOUT exposing them to the browser bundle.
  env: {
    AUTH_JWT_SECRET: process.env.AUTH_JWT_SECRET,
  },

  // Webpack: prevent Node.js-only modules being bundled for the browser
  webpack: (config, { isServer }) => {
    if (!isServer) {
      config.resolve.fallback = {
        ...config.resolve.fallback,
        fs:     false,
        path:   false,
        crypto: false,
      };
    }
    return config;
  },
};

module.exports = nextConfig;
