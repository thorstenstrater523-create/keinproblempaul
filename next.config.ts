import type { NextConfig } from "next";

const nextConfig: NextConfig = {
  /* config options here */
  async rewrites() {
    return [
      { source: "/wissen", destination: "/wissen/index.html" },
      { source: "/wissen/", destination: "/wissen/index.html" },
    ];
  },
};

export default nextConfig;
