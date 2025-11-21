import WebViewer from '@pdftron/webviewer';

const app = document.getElementById('app');

const licenseKey = import.meta.env.VITE_PDFTRONKEY;
const initialDoc = '/letter_template.docx';
WebViewer({
  path: '/webviewer/public',
  licenseKey,
  enableOfficeEditing: true,
  officeMode: 'docx',
  initialDoc,
  fullAPI: true
}, app)
  .then(async instance => {
    const { Core, UI } = instance;
    const testButton = new UI.Components.CustomButton({
      dataElement: 'customButton',
      className: 'custom-button-class',
      label: 'Fill Template',
      type: 'actionButton',
      title: 'Fill Template',
      onClick: async () => {
        await runTemplateFill(instance);
      },
      style: {
        backgroundColor: '#F1F3F5'
      }
    });
    const defaultHeader = instance.UI.getModularHeader('default-top-header')
    defaultHeader.setItems([...defaultHeader.items, testButton]);

    const jsonDataString = {
      "company_name": "Some cool company",
      "applicant_first_name": "Joe",
      "applicant_surname": "Bloggs",
      "Date": "01-01-2111",
      "sender_name": "Julia Forbes",
      "logo": { "image_url": "http://localhost:5173/logo-angular.png", "width": 64, "height": 64 },
      "short_text": "Lorem ipsum dolor, .etc",
      "long_text": "Sed ut perspiciatis unde omnis iste natus error sit voluptatem accusantium doloremque laudantium, totam rem aperiam, eaque ipsa quae ab illo inventore veritatis et quasi architecto beatae vitae dicta sunt.",
      "tblh1": "Services",
      "tblh3": "Charge",
      "billed_items": { "insert_rows": [["Wireless", "$42.34"], ["Long Distance", "$12.55"], ["Data", "$14.89"]] },
      "totals": { "insert_rows": [["", "Tax:", "$8.37"], ["", "Balance:", "$12.52"], ["", "Total Due:", "$90.67"]] },
      "items": [
        { "item": "Wireless", "charge": "$42.34" }
        ,
        { "item": "Long Distance", "charge": "$12.55" }
        ,
        { "item": "Data", "charge": "$14.89" }
      ],
      "balance": "$12.52",
      "total_due": "$82.30",
      "var": [
        { "item": "First iteration." },
        { "item": "Second iteration." }
      ]
    }

    const runTemplateFill = async () => {
      const doc = await Core.createDocument('/letter_template.docx');
      await doc.applyTemplateValues(jsonDataString);
      await instance.UI.loadDocument(doc);
    }
  });