export default {
  content: ["./index.html", "./src/**/*.{js,jsx}"],
  theme: {
    extend: {
      colors: {
        grabon: {
          green: "#16803c",
          red: "#b42318",
          ink: "#15201b",
          muted: "#66756d",
          line: "#dfe7df",
          wash: "#f5f8f3"
        }
      },
      boxShadow: {
        soft: "0 16px 45px rgba(21, 32, 27, 0.08)"
      }
    }
  },
  plugins: []
};
