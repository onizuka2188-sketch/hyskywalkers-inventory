/** @type {import('tailwindcss').Config} */
export default {
  // 어떤 파일들에서 Tailwind 디자인 클래스를 찾을지 지정합니다.
  content: [
    "./index.html",
    "./src/**/*.{js,ts,jsx,tsx}",
  ],
  theme: {
    extend: {
      // 나중에 팀 고유의 색상이나 폰트를 추가하고 싶을 때 여기에 적습니다.
    },
  },
  plugins: [],
}