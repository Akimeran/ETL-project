import axios from "axios";
import excel from "exceljs";

const instance = axios.create({
  baseURL: "https://jsonplaceholder.typicode.com",
});

async function getData() {
  try {
    const workbook = new excel.Workbook();
    const sheet = workbook.addWorksheet("Users");

    // Define columns based on the API response structure
    sheet.columns = [
      { header: "ID", key: "id", width: 10 },
      { header: "Name", key: "name", width: 30 },
      { header: "Username", key: "username", width: 25 },
      { header: "Email", key: "email", width: 30 },
      { header: "City", key: "city", width: 20 },
      { header: "Company", key: "company", width: 30 },
    ];

    // Fetch data from the API
    const response = await instance.get("/users");
    const users = response.data;

    // Transform and add rows
    users.forEach((user) => {
      sheet.addRow({
        id: user.id,
        name: user.name,
        username: user.username,
        email: user.email,
        city: user.address.city,
        company: user.company.name,
      });
    });

    // Save the Excel file
    await workbook.xlsx.writeFile("./data/users.xlsx");
    console.log("Excel file saved as users.xlsx");
  } catch (err) {
    console.error("Something went wrong!", err);
  }
}

await getData();
``;
