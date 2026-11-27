const fs = require('fs');

const csvPath = 'PRIMARY_2A_Students.csv';
const lines = fs.readFileSync(csvPath, 'utf8').trim().split('\n');

let xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
 <Styles>
  <Style ss:ID="Header">
   <Font ss:Bold="1" ss:Color="#FFFFFF"/>
   <Interior ss:Color="#2D6A4F" ss:Pattern="Solid"/>
   <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
  </Style>
  <Style ss:ID="Title">
   <Font ss:Bold="1" ss:Size="14" ss:Color="#FFFFFF"/>
   <Interior ss:Color="#1E4D2B" ss:Pattern="Solid"/>
   <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
  </Style>
  <Style ss:ID="Center">
   <Alignment ss:Horizontal="Center" ss:Vertical="Center"/>
  </Style>
  <Style ss:ID="Left">
   <Alignment ss:Horizontal="Left" ss:Vertical="Center"/>
  </Style>
 </Styles>
 <Worksheet ss:Name="PRIMARY 2 A">
  <Table>
   <Column ss:Width="50"/>
   <Column ss:Width="240"/>
   <Column ss:Width="90"/>
   <Row ss:Height="28">
    <Cell ss:MergeAcross="2" ss:StyleID="Title"><Data ss:Type="String">PRIMARY 2 A - CLASS REGISTER</Data></Cell>
   </Row>
`;

lines.forEach((line, index) => {
    const parts = line.split(',').map(s => s.replace(/"/g, '').trim());
    if (parts.length < 3) return;
    const isHeader = index === 0;
    
    xml += '   <Row ss:Height="20">\n';
    if (isHeader) {
        xml += `    <Cell ss:StyleID="Header"><Data ss:Type="String">${parts[0]}</Data></Cell>\n`;
        xml += `    <Cell ss:StyleID="Header"><Data ss:Type="String">${parts[1]}</Data></Cell>\n`;
        xml += `    <Cell ss:StyleID="Header"><Data ss:Type="String">${parts[2]}</Data></Cell>\n`;
    } else {
        xml += `    <Cell ss:StyleID="Center"><Data ss:Type="Number">${parts[0]}</Data></Cell>\n`;
        xml += `    <Cell ss:StyleID="Left"><Data ss:Type="String">${parts[1]}</Data></Cell>\n`;
        xml += `    <Cell ss:StyleID="Center"><Data ss:Type="String">${parts[2]}</Data></Cell>\n`;
    }
    xml += '   </Row>\n';
});

xml += `  </Table>
 </Worksheet>
</Workbook>`;

fs.writeFileSync('PRIMARY_2A_Students.xls', xml, 'utf8');
console.log('Successfully created PRIMARY_2A_Students.xls');
