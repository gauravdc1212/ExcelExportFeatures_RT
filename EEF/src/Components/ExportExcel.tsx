import { useEffect, useState } from "react";
import * as ExcelJS from "exceljs";

interface Product {
  id: number;
  title: string;
  brand: string;
  category: string;
  price: number;
  rating: number;
  thumbnail: string;
}

interface ApiResponse {
  products: Product[];
}

const ExportExcel = () => {
  const [data, setData] = useState<Product[]>([]);

  useEffect(() => {
    const fetchData = async () => {
      try {
        const response = await fetch("https://dummyjson.com/products");
        const result: ApiResponse = await response.json();
        setData(result.products);
      } catch (error) {
        console.error(error);
      }
    };
    fetchData();
  }, []);

  const handleExportExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Products");

    sheet.columns = [
      { header: "Id", key: "id", width: 10 },
      { header: "Title", key: "title", width: 25 },
      { header: "Brand", key: "brand", width: 20 },
      { header: "Category", key: "category", width: 20 },
      { header: "Price", key: "price", width: 15 },
      { header: "Rating", key: "rating", width: 10 },
      { header: "Thumbnail", key: "thumbnail", width: 40 },
    ];

    data.map((product) => {
      sheet.addRow({
        id: product.id,
        title: product.title,
        brand: product.brand,
        category: product.category,
        price: product.price,
        rating: product.rating,
        thumbnail: product.thumbnail,
      });
    });

    const buffer = await workbook.xlsx.writeBuffer();

    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });

    const url = window.URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = url;
    anchor.download = "products.xlsx";
    anchor.click();
    window.URL.revokeObjectURL(url);
  };

  return (
    <div>
      <button onClick={handleExportExcel}>Export Excel</button>

      <table border={1}>
        <thead>
          <tr>
            <th>Title</th>
            <th>Brand</th>
            <th>Category</th>
            <th>Price</th>
            <th>Rating</th>
            <th>Thumbnail</th>
          </tr>
        </thead>

        <tbody>
          {data.map((item) => (
            <tr key={item.id}>
              <td>{item.title}</td>
              <td>{item.brand}</td>
              <td>{item.category}</td>
              <td>{item.price}</td>
              <td>{item.rating}</td>
              <td>
                {" "}
                <img
                  src={item.thumbnail}
                  alt={item.title}
                  width="60"
                  height="60"
                  style={{ objectFit: "cover", borderRadius: "5px" }}
                />
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
};

export default ExportExcel;
