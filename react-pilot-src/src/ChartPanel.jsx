import {
  Chart as ChartJS, CategoryScale, LinearScale, BarElement, Tooltip,
} from 'chart.js';
import { Bar } from 'react-chartjs-2';

ChartJS.register(CategoryScale, LinearScale, BarElement, Tooltip);

export default function ChartPanel({ data }) {
  return (
    <Bar data={data} options={{
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false } },
      scales: {
        x: { ticks: { font: { family: 'Tajawal', size: 11 } } },
        y: { ticks: { callback: (v) => v.toLocaleString('en-US') } },
      },
    }} />
  );
}
