const MODEL_LABELS = {
  naive: "Naive",
  seasonal_naive: "Seasonal naive",
  arima: "ARIMA",
  sarima: "SARIMA",
  holt_winters: "Holt-Winters",
};

function monthLabel(period) {
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  return `${months[Number(period.slice(5, 7)) - 1]} ${period.slice(0, 4)}`;
}

function niceTicks(min, max, count) {
  const span = max - min || 1;
  const raw = span / count;
  const power = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((value) => value * power).find((value) => value >= raw) || power * 10;
  const start = Math.floor(min / step) * step;
  const ticks = [];
  for (let value = start; value < max + step; value += step) ticks.push(Number(value.toFixed(6)));
  if (ticks[ticks.length - 1] < max) ticks.push(Number((ticks[ticks.length - 1] + step).toFixed(6)));
  return ticks;
}

function monthIndex(period) {
  return Number(period.slice(0, 4)) * 12 + Number(period.slice(5, 7));
}

function lineChart(target, options) {
  const width = 980;
  const height = 340;
  const left = 58;
  const right = 22;
  const top = 18;
  const bottom = 42;
  const history = options.history;
  const forecast = options.forecast || [];
  const periods = history.map((row) => row.period).concat(forecast.map((row) => row.period));
  const values = history.map((row) => row.value);
  forecast.forEach((row) => values.push(row.forecast, row.low, row.high));
  if (options.marker) values.push(options.marker.value);
  const ticks = niceTicks(Math.min(...values), Math.max(...values), 4);
  const yMin = ticks[0];
  const yMax = ticks[ticks.length - 1];
  const firstMonth = monthIndex(periods[0]);
  const lastMonth = monthIndex(periods[periods.length - 1]);
  const x = (period) => left + ((monthIndex(period) - firstMonth) / (lastMonth - firstMonth || 1)) * (width - left - right);
  const y = (value) => top + ((yMax - value) / (yMax - yMin || 1)) * (height - top - bottom);
  const historyPoints = history.map((row) => `${x(row.period).toFixed(1)},${y(row.value).toFixed(1)}`).join(" ");
  const forecastPoints = [
    `${x(history[history.length - 1].period).toFixed(1)},${y(history[history.length - 1].value).toFixed(1)}`,
    ...forecast.map((row) => `${x(row.period).toFixed(1)},${y(row.forecast).toFixed(1)}`),
  ].join(" ");
  const rangePoints = forecast.length
    ? [
        `${x(history[history.length - 1].period).toFixed(1)},${y(history[history.length - 1].value).toFixed(1)}`,
        ...forecast.map((row) => `${x(row.period).toFixed(1)},${y(row.high).toFixed(1)}`),
        ...forecast
          .slice()
          .reverse()
          .map((row) => `${x(row.period).toFixed(1)},${y(row.low).toFixed(1)}`),
        `${x(history[history.length - 1].period).toFixed(1)},${y(history[history.length - 1].value).toFixed(1)}`,
      ].join(" ")
    : "";

  const grid = ticks
    .map((tick) => {
      const yy = y(tick).toFixed(1);
      return `<line class="grid" x1="${left}" x2="${width - right}" y1="${yy}" y2="${yy}"></line>
        <text class="tick" x="${left - 8}" y="${Number(yy) + 4}" text-anchor="end">${options.formatTick(tick)}</text>`;
    })
    .join("");

  const labelPeriods = [periods[0], history[Math.floor((history.length - 1) / 2)].period, periods[periods.length - 1]];
  const labels = [...new Set(labelPeriods)]
    .map((period) => {
      const anchor = period === periods[0] ? "start" : period === periods[periods.length - 1] ? "end" : "middle";
      return `<text class="tick" x="${x(period).toFixed(1)}" y="${height - 12}" text-anchor="${anchor}">${monthLabel(period)}</text>`;
    })
    .join("");

  let marker = "";
  if (options.marker) {
    const markerX = x(options.marker.period);
    const markerY = y(options.marker.value);
    const labelY = markerY - 28 < top + 12 ? markerY + 24 : markerY - 28;
    marker = `<circle class="marker" cx="${markerX.toFixed(1)}" cy="${markerY.toFixed(1)}" r="5"></circle>
      <text class="marker-label" x="${(markerX - 12).toFixed(1)}" y="${labelY.toFixed(1)}" text-anchor="end">${options.marker.label}</text>`;
  }

  target.innerHTML = `<svg class="chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="${options.title}">
    <text class="axis-label" x="16" y="${height / 2}" transform="rotate(-90 16 ${height / 2})">${options.yLabel}</text>
    ${grid}
    ${rangePoints ? `<polygon class="range" points="${rangePoints}"></polygon>` : ""}
    <polyline class="history-line" points="${historyPoints}"></polyline>
    ${forecast.length ? `<polyline class="forecast-line" points="${forecastPoints}"></polyline>` : ""}
    ${marker}
    ${labels}
  </svg>`;
}

function barChart(target, scores, winner, unit) {
  const names = ["naive", "seasonal_naive", "arima", "sarima", "holt_winters"];
  const width = 980;
  const height = 280;
  const left = 58;
  const right = 22;
  const top = 28;
  const bottom = 48;
  const max = Math.max(...names.map((name) => scores[name]));
  const ticks = niceTicks(0, max, 4);
  const yMax = ticks[ticks.length - 1];
  const plotHeight = height - top - bottom;
  const slot = (width - left - right) / names.length;
  const bars = names
    .map((name, index) => {
      const value = scores[name];
      const barHeight = (value / yMax) * plotHeight;
      const x = left + index * slot + slot * 0.22;
      const y = top + plotHeight - barHeight;
      const klass = name === winner ? "bar winner" : "bar";
      return `<rect class="${klass}" x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${(slot * 0.56).toFixed(1)}" height="${barHeight.toFixed(1)}"></rect>
        <text class="bar-value" x="${(x + slot * 0.28).toFixed(1)}" y="${(y - 8).toFixed(1)}" text-anchor="middle">${value.toFixed(2)}</text>
        <text class="tick" x="${(x + slot * 0.28).toFixed(1)}" y="${height - 16}" text-anchor="middle">${MODEL_LABELS[name]}</text>`;
    })
    .join("");
  const grid = ticks
    .map((tick) => {
      const yy = top + plotHeight - (tick / yMax) * plotHeight;
      return `<line class="grid" x1="${left}" x2="${width - right}" y1="${yy.toFixed(1)}" y2="${yy.toFixed(1)}"></line>
        <text class="tick" x="${left - 8}" y="${(yy + 4).toFixed(1)}" text-anchor="end">${tick.toFixed(2)}</text>`;
    })
    .join("");
  target.innerHTML = `<svg class="chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="One-month mean absolute error by model, ${unit}">
    ${grid}${bars}
  </svg>`;
}

function recent(rows, months) {
  return rows.slice(-months);
}

async function drawForecasts() {
  const response = await fetch("forecast-data.json");
  const data = await response.json();
  const cpiChart = document.querySelector("#cpi-chart");
  const cpiErrorChart = document.querySelector("#cpi-error-chart");
  const retailIndexChart = document.querySelector("#retail-index-chart");
  const retailYoyChart = document.querySelector("#retail-yoy-chart");
  const retailErrorChart = document.querySelector("#retail-error-chart");

  if (cpiChart) {
    lineChart(cpiChart, {
      title: "Headline CPI over the last two years, with the SARIMA path",
      yLabel: "Percent",
      history: recent(data.cpi.history, 24),
      forecast: data.cpi.forward,
      formatTick: (value) => value.toFixed(1),
    });
  }

  if (cpiErrorChart) {
    barChart(cpiErrorChart, data.cpi.scores, data.cpi.winner, "percentage points");
  }

  if (retailIndexChart) {
    lineChart(retailIndexChart, {
      title: "Retail trade volume index over the last two years, with the naive path",
      yLabel: "Index",
      history: recent(data.retail_index.history, 24),
      forecast: data.retail_index.forward,
      formatTick: (value) => value.toFixed(0),
    });
  }

  if (retailYoyChart) {
    lineChart(retailYoyChart, {
      title: "Retail index year-on-year change, with the published Stats SA figure",
      yLabel: "Percent",
      history: recent(data.retail_yoy.history, 36),
      forecast: data.retail_yoy.forward,
      marker: {
        period: data.retail_yoy.published.period,
        value: data.retail_yoy.published.value,
        label: "Stats SA +2.1%",
      },
      formatTick: (value) => value.toFixed(1),
    });
  }

  if (retailErrorChart) {
    barChart(retailErrorChart, data.retail_index.scores, data.retail_index.winner, "index points");
  }
}

drawForecasts();
