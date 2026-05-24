import { createApp } from "https://unpkg.com/petite-vue?module";
createApp({
  mounted() {
    // fetch("./excel/archivo.xlsx")
    //   .then((res) => res.blob())
    //   .then((blob) =>
    //     this.readXlxs(new File([blob], "archivo.xlxs", { type: blob.type })),
    //   );
    // console.log("inicio");
  },

  async readXlxs(file) {
    if (!file) return;

    // console.log(file);

    //   const file = e.target.files[0];

    const workbook = new ExcelJS.Workbook();

    const buffer = await file.arrayBuffer();

    await workbook.xlsx.load(buffer);

    const sheet = workbook.getWorksheet(1);

    const data = [];

    sheet.eachRow((row, rowNumber) => {
      //   console.log("Fila", rowNumber, row.values);

      data.push(Array.from(row.values));
    });

    const header = Array.from(data[0]);
    const body = Array.from(data.slice(1));

    const items = body.map((body_item) => {
      const obj = {};

      header.forEach((header_item, index) => {
        obj[this.toSnakeCase(header_item ?? index)] = body_item[index] ?? null;
      });

      return obj;
    });

    const H009 = items.filter((item) => item.c_d_tienda === "H009");
    const c_digo_de_proveedor = Object.groupBy(
      H009,
      (item) => item.c_digo_de_proveedor,
    );

    const codigos = [
      ...new Set(H009.map((item) => item.c_digo_de_proveedor)),
    ].map((codigo) => {
      return c_digo_de_proveedor[codigo];
    });

    // console.log(items);
    // console.log(codigos);
    // console.log(c_digo_de_proveedor);
    // console.log("estantes");

    const estantes = document.querySelectorAll("[data-estante]");

    codigos.forEach((values, index) => {
      const estante = estantes[index];
      const value = values[0];

      estante.innerHTML = `
      
        <div>RUC : ${value.c_digo_de_proveedor}</div>
        <div>NOMBRE : ${value.nombre_de_proveedor}</div>
        <div>PRODUCTOS : 
        
        <ul>
        
        ${values
          .map((value) => {
            return `
          <li>${value.descripci_n_sap}</li>
          `;
          })
          .join("")}
        
        </ul>
        
        </div>
        

      `;
    });
  },

  toSnakeCase(text) {
    return (
      String(text ?? "")
        // Reemplaza todo lo que no sea letra o número por "_"
        .replace(/[^a-zA-Z0-9]+/g, "_")
        // Elimina "_" al inicio o final
        .replace(/^_+|_+$/g, "a")
        // Convierte a minúsculas
        .toLowerCase()
    );
  },
}).mount("#app");
