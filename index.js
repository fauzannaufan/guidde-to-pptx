const PptxGenJS = require('pptxgenjs');
const fetch = require('node-fetch');
const fs = require('fs');
const sizeOf = require('image-size');

// Example data array
async function fetchData(id) {
    const response = await fetch(`https://app.guidde.com/c/v1/quickguidde?id=${id}&forEmbed=true`, {
        "headers": {
          "accept": "*/*",
          "accept-language": "id",
          "authorization": "Bearer eyJhbGciOiJSUzI1NiIsImtpZCI6ImJkMGFlMTRkMjhkMTY1NzhiMzFjOGJlNmM4ZmRlZDM0ZDVlMWExYzEiLCJ0eXAiOiJKV1QifQ.eyJwcm92aWRlcl9pZCI6ImFub255bW91cyIsImlzcyI6Imh0dHBzOi8vc2VjdXJldG9rZW4uZ29vZ2xlLmNvbS9ndWlkZGUtcHJvZHVjdGlvbiIsImF1ZCI6Imd1aWRkZS1wcm9kdWN0aW9uIiwiYXV0aF90aW1lIjoxNzI1NDIzOTQ5LCJ1c2VyX2lkIjoiQkhESWVOUE5KR2M3STl2b2Vtb244TklWSmo0MiIsInN1YiI6IkJIREllTlBOSkdjN0k5dm9lbW9uOE5JVkpqNDIiLCJpYXQiOjE3MzQxMzkwMjksImV4cCI6MTczNDE0MjYyOSwiZmlyZWJhc2UiOnsiaWRlbnRpdGllcyI6e30sInNpZ25faW5fcHJvdmlkZXIiOiJhbm9ueW1vdXMifX0.U82x564QdPMAJ2706KqMPkpCfBwdDH_ZEZJ0o9ocK-g3IyJEFAJVMHkTIgDrpNT_uqPm7XaPPT-PrahwTalOvMi7Kwc68ybpClOrG6glBjfAyfa62Jxpgv7wBKWFo-jYfOhUZ62wVcGnXWZW-_898Py1Mx3SoSYljxfMqLu2XFBB8T6jjjo8-MQdqr6uWE2JKIE29c4h7A9gFA6tJk31nBzemguiIabiL_KxTHUmmbq1CSfUIc7G90eEudZl7LxJZqaOjKOHxFFjujD45DXc0vt-ENG18cKGgWt-4h7l6Z37w_KMFsRmI8YeUhnZ5tYRnKYOI6hyS0qrWmt-CFZkcA",
          "baggage": "sentry-environment=production,sentry-release=44.0.1,sentry-public_key=c72b354b5dce44a1bdeb51ea71e3cd01,sentry-trace_id=61f660aa8aa84aacb3de43ef9fc3c3c8,sentry-sample_rate=0,sentry-sampled=false",
          "content-type": "application/json",
          "priority": "u=1, i",
          "sec-ch-ua": "\"Google Chrome\";v=\"131\", \"Chromium\";v=\"131\", \"Not_A Brand\";v=\"24\"",
          "sec-ch-ua-mobile": "?0",
          "sec-ch-ua-platform": "\"Windows\"",
          "sec-fetch-dest": "empty",
          "sec-fetch-mode": "cors",
          "sec-fetch-site": "same-origin",
          "sentry-trace": "61f660aa8aa84aacb3de43ef9fc3c3c8-bb1cb1d6c5b409a2-0",
          "x-guidde-client": "webapp",
          "cookie": "G_ENABLED_IDPS=google; _gcl_au=1.1.1339372726.1734097426; firstVisit=1; _fbp=fb.1.1734097427155.99612399984632030; __hstc=34884734.51a27314b8a542f30224c07049721812.1734097431965.1734097431965.1734097431965.1; hubspotutk=51a27314b8a542f30224c07049721812; __hssrc=1; _gid=GA1.2.102808703.1734097432; __stripe_mid=3df9b526-63b3-4d3a-95d0-5b74835b4c8acd44cb; intercom-id-ejamtgjy=9e969013-e23e-4719-881d-6f9197a726ab; intercom-session-ejamtgjy=; intercom-device-id-ejamtgjy=d7eac654-f9b9-44e5-ba77-78e3921b4304; _ga=GA1.1.1613058779.1734097427; _ga_Q7M695SJ34=GS1.1.1734100349.2.1.1734100353.56.0.0",
          "Referer": "https://app.guidde.com/share/playbooks/6XwTrgXtXyUYW7CyniJrDw",
          "Referrer-Policy": "strict-origin-when-cross-origin"
        },
        "body": null,
        "method": "GET"
      });
    const data = await response.json();
    return data.playbook.steps.map(el => ({
        img: el.drawnScreenshot,
        text: el.subtitles ? el.subtitles.map(x => x.text).join(" ") : ""
    }))
}

// Function to download an image and save it locally
async function downloadImage(url) {
  const response = await fetch(url);
  const buffer = await response.buffer();
  const filename = `image_${Date.now()}.png`;
  fs.writeFileSync(filename, buffer);
  return filename;
}

async function getImageSize(url) {
    try {
      // Fetch the image data as a stream
      const response = await fetch(url);
      const buffer = await response.buffer();
  
      // Use image-size to get the image's dimensions
      const dimensions = sizeOf(buffer);
  
      return dimensions.height / dimensions.width * 13.33;
    } catch (error) {
      console.error('Error fetching image:', error);
      return null;
    }
}

// Function to create slides from data array
async function createPresentation(id, title) {
  const data = await fetchData(id);
  const referenceImageUrl = data[2].img;
  const height = await getImageSize(referenceImageUrl);
  const imagePaths = []; // Array to store image paths for cleanup after the presentation is created.

  // Create a new PowerPoint presentation
  const pptx = new PptxGenJS();
  pptx.defineLayout({ name:'Custom', width:13.33, height:height });
  pptx.layout = 'Custom'

  for (let item of data) {
    const slide = pptx.addSlide(); // Add a new slide
    
    // Add text box
    slide.addNotes(item.text);
    
    // Download the image and add it to the slide
    const imgPath = await downloadImage(item.img);
    imagePaths.push(imgPath); // Store the image path for later cleanup
    
    slide.addImage({
      path: imgPath,
      x: 0, y: 0, w: 13.33, h: height
    });
  }

  // Save the PowerPoint presentation
  await pptx.writeFile({ fileName: title+'.pptx' });

  // Cleanup: Delete the temporary image files after the PowerPoint file is created
  imagePaths.forEach(imgPath => {
    fs.unlinkSync(imgPath);
  });

  console.log('PowerPoint presentation created successfully!');
}

// Call the function to create the PowerPoint presentation
const guiddelink = 'https://app.guidde.com/share/playbooks/6KgfTqXCPihkxT74FA4HGV';
const title = '3.2 Generating React Native App Installers with AppChef';
const id = guiddelink.substring(guiddelink.lastIndexOf('/')+1)
createPresentation(id, title).catch((err) => {
  console.error('Error creating presentation:', err);
});
