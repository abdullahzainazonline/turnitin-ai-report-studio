import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  serverExternalPackages: ["pdf-lib", "@pdf-lib/fontkit"],
  outputFileTracingIncludes: {
    "/api/generate": ["./public/assets/**/*", "./public/fonts/**/*"],
  },
};

export default nextConfig;
