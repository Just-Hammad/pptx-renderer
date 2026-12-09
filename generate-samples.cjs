// Generates the two sample decks for the chart issues with pptxgenjs 4.0.1.
// Usage: node generate-samples.cjs  (writes category-names.pptx and doughnut-labels.pptx)
const pptxgen = require('pptxgenjs')

async function categoryNames() {
    const pres = new pptxgen()
    pres.layout = 'LAYOUT_16x9'
    const slide = pres.addSlide()
    slide.addText('Column chart: category names under the bars', { x: 0.5, y: 0.25, w: 9, h: 0.5, fontSize: 18 })
    slide.addChart(
        pres.ChartType.bar,
        [
            { name: '2025', labels: ['Jan', 'Feb', 'Mar'], values: [1.8, 1.7, 1.1] },
            { name: '2026', labels: ['Jan', 'Feb', 'Mar'], values: [1.9, 1.8, 1.2] }
        ],
        { x: 0.5, y: 0.9, w: 9, h: 4.4, barDir: 'col', showLegend: true, legendPos: 't', showValue: true, dataLabelFormatCode: '0.0' }
    )
    await pres.writeFile({ fileName: 'category-names.pptx' })
}

async function doughnutLabels() {
    const pres = new pptxgen()
    pres.layout = 'LAYOUT_16x9'
    const slide = pres.addSlide()
    slide.addText('Doughnut chart: white percentage labels', { x: 0.5, y: 0.25, w: 9, h: 0.5, fontSize: 18 })
    slide.addChart(
        pres.ChartType.doughnut,
        [{ name: 'Share', labels: ['A', 'B', 'C', 'D'], values: [35, 30, 20, 15] }],
        {
            x: 2.5, y: 0.9, w: 5, h: 4.4, holeSize: 50, showLegend: false,
            showPercent: true, showValue: false, dataLabelColor: 'FFFFFF',
            chartColors: ['1F4E79', '8C3B1E', '2E7D5B', '6B4C9A']
        }
    )
    await pres.writeFile({ fileName: 'doughnut-labels.pptx' })
}

categoryNames().then(doughnutLabels)
