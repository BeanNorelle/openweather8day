// require("dotenv").config();
// const axios = require("axios");

// const apiKey = process.env.OPENWEATHER_API_KEY;
// const lat = 8.4542;
// const lon = 124.6319;

// async function get8DayForecast() {
//   try {
//     const url = `https://api.openweathermap.org/data/3.0/onecall?lat=${lat}&lon=${lon}&exclude=minutely,hourly,current,alerts&units=metric&appid=${apiKey}`;

//     const response = await axios.get(url);
//     const daily = response.data.daily;

//     daily.forEach((day, i) => {
//       const date = new Date(day.dt * 1000).toLocaleDateString();
//       console.log(`\nDay ${i + 1} — ${date}`);
//       console.log("🌡️ Temp:", day.temp.day + "°C");
//       console.log("🌙 Night:", day.temp.night + "°C");
//       console.log("🌥️ Weather:", day.weather[0].description);
//       console.log("💧 Humidity:", day.humidity + "%");
//       console.log("☔ Rain:", (day.rain || 0) + " mm");
//     });

//   } catch (err) {
//     console.error("Error:", err.response?.data || err);
//   }
// }


// navigator.geolocation.getCurrentPosition(async (pos) => {
//   const lat = pos.coords.latitude;
//   const lon = pos.coords.longitude;


//   const url = `https://api.openweathermap.org/data/2.5/weather?lat=${lat}&lon=${lon}&units=metric&appid=${apiKey}`;

//   const res = await fetch(url);
//   const data = await res.json();

//   console.log("Current weather:", data.weather[0].description);
// });


// // get8DayForecast();


require("dotenv").config();
const axios = require("axios");
const ExcelJS = require("exceljs");

const apiKey = process.env.OPENWEATHER_API_KEY;

const cities = [
  { name: "Cagayan de Oro", lat: 8.48222, lon: 124.64722 },
  { name: "Iligan City", lat: 8.25, lon: 124.4 },
];

async function get8DayRainForecast(lat, lon) {
  const url = `https://api.openweathermap.org/data/3.0/onecall?lat=${lat}&lon=${lon}&exclude=current,minutely,hourly,alerts&units=metric&appid=${apiKey}`;
  const res = await axios.get(url);
  const daily = res.data.daily;

  return daily.slice(0, 8).map((day) => day.rain ?? 0); // Only rainfall, 8 days
}

async function main() {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Rainfall Forecast");

  // Header row
  sheet.addRow(["Name", "Day 1", "Day 2", "Day 3", "Day 4", "Day 5", "Day 6", "Day 7", "Day 8"]);

  for (const city of cities) {
    const rain = await get8DayRainForecast(city.lat, city.lon);

    sheet.addRow([city.name, ...rain]);
  }

  await workbook.xlsx.writeFile("rainfall_forecast.xlsx");
  console.log("Excel file created: rainfall_forecast.xlsx");
}

main().catch(console.error);
