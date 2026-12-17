import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import { supabase } from "./supabase.js";

async function loggaIn(
  email,
  password
) {
  
  const { error } =
  
    await supabase.auth.signInWithPassword({
      email,
      password,
    });

  if (error) {
    alert(error.message);
    return null;
  }

  const {
    data: { user },
  } = await supabase.auth.getUser();

  return user;
}
async function skapaKonto(
  email,
  password
) {
  const { error } =
    await supabase.auth.signUp({
      email,
      password,
    });

  if (error) {
    alert(error.message);
    return;
  }

  alert(
    "Kontot skapades. Kontrollera din e-post om bekräftelse krävs."
  );
}
const {
  data: { user },
} = await supabase.auth.getUser();

function App() {
  const [search, setSearch] = useState("");
  const [nyProdukt, setNyProdukt] = useState("");
  const [nyPlats, setNyPlats] = useState(
    "Höger skåp - Hylla 1"
    
  );
  const [nyKategori, setNyKategori] =
  useState("");
const [kategorier, setKategorier] =
  useState([]);
  const [nyKategoriNamn,
  setNyKategoriNamn] =
  useState("");
  const [
  nyUnderkategoriNamn,
  setNyUnderkategoriNamn,
] = useState("");
const [userId, setUserId] =
  useState(null);
const [email, setEmail] =
  useState("");

const [password, setPassword] =
  useState("");

const [inloggad,
  setInloggad] =
  useState(false);

const regler = [
  {
    sökord: "tomat",
    kategori: "Grönsakskonserv",
    underkategori: "Tomat",
  },

  {
    sökord: "oliv",
    kategori: "Grönsakskonserv",
    underkategori: "Oliver",
  },

  {
    sökord: "penne",
    kategori: "Pasta",
    underkategori: "Penne",
  },

  {
    sökord: "spaghetti",
    kategori: "Pasta",
    underkategori: "Spaghetti",
  },
];
const [
  underkategorier,
  setUnderkategorier,
] = useState([]);

const [nyUnderkategori,
  setNyUnderkategori] =
  useState("");
const [nyttDatum, setNyttDatum] =
  useState("");
  const [excelData, setExcelData] =
  useState([]);
  const [redigerarIndex,
  setRedigerarIndex] =
  useState(null);
const [produkter, setProdukter] =
  useState([]);

  

async function testSupabase() {
  const { data, error } =
    await supabase
      .from("produkter")
      .select("*");

  console.log(data);

  if (error) {
    console.error(error);
  }
}
async function hämtaProdukter() {
  
  const {
  data: { user },
} = await supabase.auth.getUser();

const { data, error } =
  await supabase
    .from("produkter")
    .select("*")
    .eq("user_id", user.id);


  if (error) {
    console.error(error);
    return;
  }

  setProdukter(data || []);
}
// useEffect(() => {
//   localStorage.setItem(
//     "skafferi",
//     JSON.stringify(produkter)
//   );
// }, [produkter]);

 async function taBortProdukt(id) {
  const { error } =
    await supabase
      .from("produkter")
      .delete()
      .eq("id", id);

  if (error) {
    alert(error.message);
    return;
  }

  await hämtaProdukter();
}
async function hämtaKategorier() {
  const {
  data: { user },
} = await supabase.auth.getUser();

const { data, error } =
  await supabase
    .from("kategorier")
    .select("*")
    .eq("user_id", user.id)
    .order("namn");

  if (error) {
    alert(
      "Fel: " +
      error.message
    );
    return;
  }

  setKategorier(
    data.map(
      (kategori) =>
        kategori.namn
    )
  );
}
async function skapaKategori() {
  if (!nyKategoriNamn.trim())
    return;

  const { error } =
    await supabase
      .from("kategorier")
      .insert([
        {
          user_id: user.id,
          namn:
            nyKategoriNamn,
        },
      ]);

  if (error) {
    alert(error.message);
    return;
  }

  await hämtaKategorier();

  setNyKategoriNamn("");
}
async function skapaUnderkategori() {
  if (!nyKategori) {
    alert(
      "Välj kategori först"
    );
    return;
  }

  if (
    !nyUnderkategoriNamn.trim()
  ) {
    return;
  }

  const { error } =
    await supabase
      .from("underkategorier")
      .insert([
        {
          user_id: user.id,
          kategori:
            nyKategori,
          namn:
            nyUnderkategoriNamn,
        },
      ]);

  if (error) {
    alert(error.message);
    return;
  }

  await hämtaUnderkategorier();

  setNyUnderkategoriNamn(
    ""
  );
}
async function hämtaUnderkategorier() {
  const {
  data: { user },
} = await supabase.auth.getUser();

const { data, error } =
  await supabase
    .from("underkategorier")
    .select("*")
    .eq("user_id", user.id)
    .order("namn");
  if (error) {
    console.error(error);
    return;
  }
console.log(data);
  setUnderkategorier(
    data || []
  );
}
function hämtaFärg(datum) {
  if (!datum) return "#eeeeee";

  const idag = new Date();
  const utgång = new Date(datum);

  const dagar =
    (utgång - idag) /
    (1000 * 60 * 60 * 24);

  if (dagar < 0) return "#ffb3b3";
  if (dagar < 30) return "#ffd699";
  if (dagar < 90) return "#fff3b0";

  return "#b8ffb8";
}
function föreslåKategori(namn) {
  const namnLower =
    namn.toLowerCase();

  const träff = regler.find(
    (regel) =>
      namnLower.includes(
        regel.sökord
      )
  );

  if (!träff) return;

  setNyKategori(träff.kategori);
  
}
function importeraExcel(event) {
  const fil = event.target.files[0];

  if (!fil) return;

  const reader = new FileReader();

 reader.onload = async (e) => {
    const data = new Uint8Array(
      e.target.result
    );

    const workbook =
      XLSX.read(data, {
        type: "array",
      });

    const sheet =
      workbook.Sheets[
        workbook.SheetNames[0]
      ];
      const json =
  XLSX.utils.sheet_to_json(
    sheet
  );

    const importeradeProdukter =
  json.map((rad) => ({

    namn: rad["Vara"] || "",

    datum:
  typeof rad[
    "Utgångsdatum [ÅÅÅÅ-MM-DD]"
  ] === "number"
    ? XLSX.SSF.format(
        "yyyy-mm-dd",
        rad[
          "Utgångsdatum [ÅÅÅÅ-MM-DD]"
        ]
      )
    : rad[
        "Utgångsdatum [ÅÅÅÅ-MM-DD]"
      ] || "",

    plats:
      rad["Förvaringsplats"] ||
      "",

    kategori:
      rad["Kategori"] || "",

    underkategori:
      rad["Underkategori"] ||
      "",
  }));

setProdukter(
  importeradeProdukter
);

const { error } = await supabase
  .from("produkter")
  .insert(importeradeProdukter);

if (error) {
  alert(
    "Supabase-fel: " +
      error.message
  );
} else {
  alert(
    "Produkter sparade i Supabase!"
  );
}

setExcelData(json);
  };

  reader.readAsArrayBuffer(fil);
}
  async function läggTillProdukt() {
    if (!nyProdukt.trim()) return;
if (redigerarIndex !== null) {
  const { error } =
    await supabase
      .from("produkter")
      .update({
        namn: nyProdukt,
        kategori:
          nyKategori,
        underkategori:
          nyUnderkategori,
        plats: nyPlats,
        datum: nyttDatum,
      })
      .eq(
        "id",
        redigerarIndex
      );

  if (error) {
    alert(error.message);
    return;
  }

  await hämtaProdukter();

  setRedigerarIndex(null);
  setNyProdukt("");
  setNyKategori("");
  setNyUnderkategori("");
  setNyPlats(
    "Höger skåp - Hylla 1"
  );
  setNyttDatum("");

  return;
}
const {
  data: { user },
} = await supabase.auth.getUser();
    const { error } = await supabase
  .from("produkter")
  .insert([
    {
      namn: nyProdukt,
      kategori: nyKategori,
      underkategori: nyUnderkategori,
      plats: nyPlats,
      datum: nyttDatum,
      user_id: user.id,
    },
  ]);

if (error) {
  alert(error.message);
  return;
}

await hämtaProdukter();

    setNyProdukt("");
    setNyttDatum("");
  }
  
const användFörst = [...produkter]
  .filter((produkt) => produkt.datum)
  .sort(
    (a, b) =>
      new Date(a.datum) -
      new Date(b.datum)
  );
 const filtrerade = produkter.filter(
  (produkt) => {
    const söktext =
      search.toLowerCase();

    return (
      (produkt.namn || "")
        .toLowerCase()
        .includes(söktext) ||

      (produkt.kategori || "")
        .toLowerCase()
        .includes(söktext) ||

      (produkt.underkategori || "")
        .toLowerCase()
        .includes(söktext) ||

      (produkt.plats || "")
        .toLowerCase()
        .includes(söktext)
    );
  }
);
const utgångna = produkter.filter(
  (produkt) => {
    if (!produkt.datum) return false;

    return (
      new Date(produkt.datum) <
      new Date()
    );
  }
).length;

const inom30 = produkter.filter(
  (produkt) => {
    if (!produkt.datum) return false;

    const dagar =
      (new Date(produkt.datum) -
        new Date()) /
      (1000 * 60 * 60 * 24);

    return dagar >= 0 && dagar < 30;
  }
).length;

const inom90 = produkter.filter(
  (produkt) => {
    if (!produkt.datum) return false;

    const dagar =
      (new Date(produkt.datum) -
        new Date()) /
      (1000 * 60 * 60 * 24);

    return dagar >= 30 && dagar < 90;
  }
).length;
const grupper = {};

filtrerade.forEach((produkt) => {
  const kategori =
    produkt.kategori || "Övrigt";

  const underkategori =
    produkt.underkategori || "Övrigt";

  if (!grupper[kategori]) {
    grupper[kategori] = {};
  }

  if (
    !grupper[kategori][underkategori]
  ) {
    grupper[kategori][underkategori] =
      [];
  }

  grupper[kategori][underkategori].push(
    produkt
  );
});

const platser = {};

filtrerade.forEach((produkt) => {
  const plats =
    produkt.plats || "Okänd";

  if (!platser[plats]) {
    platser[plats] = [];
  }

  platser[plats].push(produkt);
});
if (!inloggad) {
  return (
    <div
      style={{
        maxWidth: "400px",
        margin: "50px auto",
        padding: "20px",
      }}
    >
      <h1>🏠 Skafferi</h1>
<style>{`
  summary {
    display: block;
    list-style: none;
  }

  summary::-webkit-details-marker {
    display: none;
  }
`}</style>
      <input
        type="email"
        placeholder="E-post"
        value={email}
        onChange={(e) =>
          setEmail(
            e.target.value
          )
        }
        style={{
          width: "100%",
          padding: "12px",
          marginBottom: "10px",
        }}
      />

      <input
        type="password"
        placeholder="Lösenord"
        value={password}
        onChange={(e) =>
          setPassword(
            e.target.value
          )
        }
        style={{
          width: "100%",
          padding: "12px",
          marginBottom: "10px",
        }}
      />

      <button
        onClick={async () => {
  const user =
    await loggaIn(
      email,
      password
    );

  if (user) {
    setInloggad(true);

    await hämtaProdukter();
    await hämtaKategorier();
    await hämtaUnderkategorier();
  }
}}
        style={{
          width: "100%",
          padding: "12px",
        }}
      >
        Logga in
      </button>
      <button
  onClick={() =>
    skapaKonto(
      email,
      password
    )
  }
  style={{
    width: "100%",
    padding: "12px",
    marginTop: "10px",
  }}
>
  Skapa konto
</button>
    </div>
  );
}

  return (
    <div
      style={{
        padding: "20px",
        fontFamily: "Arial",
        maxWidth: "800px",
        margin: "0 auto",
      }}
    >
      <h1>🏠 Skafferi</h1>
      
<div
  style={{
    background: "#f5f5f5",
    padding: "12px",
    borderRadius: "10px",
    marginBottom: "20px",
  }}
>
  <div>
    📦 Totalt antal produkter:
    {" "}
    {produkter.length}
  </div>

  <div>
    🔴 Utgångna: {utgångna}
  </div>

  <div>
    🟠 Inom 30 dagar:
    {" "}
    {inom30}
  </div>

  <div>
    🟡 Inom 90 dagar:
    {" "}
    {inom90}
  </div>
  <div>
  Datakälla: {
    produkter.length > 200
      ? "Excel-import"
      : "Lokala testdata"
  }
</div>
</div>
<div
  style={{
    display: "flex",
    gap: "10px",
    marginBottom: "20px",
  }}
>
  <input
    type="text"
    placeholder="Sök produkt..."
    value={search}
    onChange={(e) =>
      setSearch(e.target.value)
    }
    style={{
      flex: 1,
      padding: "12px",
    }}
  />

  <button
    onClick={() =>
      setSearch("")
    }
  >
    ✖
  </button>
</div>
{search && (
  <div
    style={{
      marginBottom: "20px",
      color: "#666",
      fontSize: "14px",
    }}
  >
    {filtrerade.length} träffar
  </div>
)}

      <input
        type="text"
        placeholder="Ny produkt..."
        value={nyProdukt}
        onChange={(e) => {
  const värde =
    e.target.value;

  setNyProdukt(värde);

  föreslåKategori(värde);

  const match =
  produkter.find(
    (produkt) =>
      produkt.namn
        ?.toLowerCase()
        .includes(
          värde.toLowerCase()
        ) ||
      värde
        .toLowerCase()
        .includes(
          produkt.namn?.toLowerCase()
        )
  );

  if (match) {
    setNyKategori(
      match.kategori || ""
    );

    setNyPlats(
      match.plats || ""
    );
  }
}}
        style={{
          width: "100%",
          padding: "12px",
          marginBottom: "10px",
        }}
      />
      {nyProdukt.length > 1 && (
  <div
    style={{
      border: "1px solid #ccc",
      marginBottom: "10px",
      maxHeight: "150px",
      overflowY: "auto",
    }}
  >
    {produkter
      .filter((produkt) =>
        produkt.namn
          ?.toLowerCase()
          .includes(
            nyProdukt.toLowerCase()
          )
      )
      .slice(0, 5)
      .map((produkt) => (
        <div
          key={produkt.id}
          style={{
            padding: "8px",
            cursor: "pointer",
            borderBottom:
              "1px solid #eee",
          }}
          onClick={() => {
            setNyProdukt(
              produkt.namn
            );

            setNyKategori(
              produkt.kategori ||
                ""
            );

            setNyUnderkategori(
              produkt.underkategori ||
                ""
            );

            setNyPlats(
              produkt.plats ||
                ""
            );
          }}
        >
          {produkt.namn}
        </div>
      ))}
  </div>
)}

<div
  style={{
    display: "flex",
    gap: "10px",
    marginBottom: "10px",
  }}
>
  <input
    type="text"
    placeholder="Ny kategori..."
    value={nyKategoriNamn}
    onChange={(e) =>
      setNyKategoriNamn(
        e.target.value
      )
    }
    style={{
      flex: 1,
      padding: "12px",
    }}
  />

  <button
    onClick={skapaKategori}
    style={{
      padding: "12px 16px",
    }}
  >
    ➕
  </button>
</div>
      {nyProdukt.length > 1 && (
  <div
    style={{
      border: "1px solid #ccc",
      marginBottom: "10px",
      maxHeight: "150px",
      overflowY: "auto",
    }}
  >
    {produkter
      .filter((produkt) =>
        produkt.namn
          ?.toLowerCase()
          .includes(
            nyProdukt.toLowerCase()
          )
      )
      .slice(0, 5)
      .map((produkt) => (
        <div
          key={produkt.id}
          style={{
            padding: "8px",
            cursor: "pointer",
            borderBottom:
              "1px solid #eee",
          }}
          onClick={() => {
            setNyProdukt(
              produkt.namn
            );

            setNyKategori(
              produkt.kategori ||
                ""
            );

            setNyUnderkategori(
              produkt.underkategori ||
                ""
            );

            setNyPlats(
              produkt.plats ||
                ""
            );
          }}
        >
          {produkt.namn}
        </div>
      ))}
  </div>
)}

<select
  value={nyKategori}
  onChange={(e) =>
    setNyKategori(e.target.value)
  }
  style={{
    width: "100%",
    padding: "12px",
    marginBottom: "10px",
  }}
>
  <option value="">
    Välj kategori
  </option>

  {kategorier.map((kategori) => (
    <option
      key={kategori}
      value={kategori}
    >
      {kategori}
    </option>
  ))}
</select>
<div
  style={{
    display: "flex",
    gap: "10px",
    marginBottom: "10px",
  }}
>
  <input
    type="text"
    placeholder="Ny underkategori..."
    value={
      nyUnderkategoriNamn
    }
    onChange={(e) =>
      setNyUnderkategoriNamn(
        e.target.value
      )
    }
    style={{
      flex: 1,
      padding: "12px",
    }}
  />

  <button
    onClick={
      skapaUnderkategori
    }
  >
    ➕
  </button>
</div>

  <select
  value={nyUnderkategori}
  onChange={(e) =>
    setNyUnderkategori(
      e.target.value
    )
  }
  style={{
    width: "100%",
    padding: "12px",
    marginBottom: "10px",
  }}
>
  <option value="">
    Välj underkategori
  </option>

  {underkategorier
  .filter(
    (underkategori) =>
      underkategori.kategori ===
      nyKategori
  )
  .map(
    (underkategori) => (
      <option
        key={underkategori.id}
        value={
          underkategori.namn
        }
      >
        {underkategori.namn}
      </option>
    )
  )}
</select>
      <select
        value={nyPlats}
        onChange={(e) =>
          setNyPlats(e.target.value)
        }
        style={{
          width: "100%",
          padding: "12px",
          marginBottom: "10px",
        }}
      >
        <option>
Höger skåp, Hylla 1
</option>

<option>
Höger skåp, Hylla 2
</option>

<option>
Höger skåp, Hylla 3
</option>

<option>
Höger skåp, Hylla 4
</option>

<option>
Vänster Skåp, Hylla 1
</option>

<option>
Vänster Skåp, Hylla 2
</option>

<option>
Vänster Skåp, Hylla 3
</option>

<option>
Nedre Skåp, Hylla 1
</option>

<option>
Nedre Skåp, Hylla 2
</option>

<option>
Nedre Skåp, Hylla 3
</option>

<option>
Nedre Skåp, Hylla 4
</option>

<option>
Hallskåp
</option>
      </select>
<input
  type="date"
  value={nyttDatum}
  onChange={(e) =>
    setNyttDatum(e.target.value)
  }
  style={{
    width: "100%",
    padding: "12px",
    marginBottom: "10px",
  }}
/>
      <button onClick={läggTillProdukt}>
  {redigerarIndex !== null
    ? "💾 Spara ändringar"
    : "➕ Lägg till"}
</button>

      <hr />
<h2>
⚠️ Använd först ({användFörst.length})
</h2>

{användFörst.slice(0, 5).map((produkt) => (
  <div
    key={"först-" + produkt.namn}
    style={{
      background: "#fff8e1",
      borderLeft: "5px solid orange",
      padding: "10px",
      marginBottom: "8px",
    }}
  >
    <strong>{produkt.namn}</strong>

    <div>
      📅 {produkt.datum}
    </div>
  </div>
))}


<hr />
<h2>📦 Produktgrupper</h2>

{Object.entries(grupper).map(
  ([kategori, underkategorier]) => (
    <details
  key={kategori}
  style={{
    marginBottom: "8px",
  }}
>
      <summary
  style={{
    listStyle: "none",
    fontSize: "20px",
    padding: "5px 0",
  }}
>
  📂 {kategori}
</summary>

      {Object.entries(
        underkategorier
      ).map(
        ([
          underkategori,
          produkter,
        ]) => (
          <details
  key={
    kategori +
    underkategori
  }
  style={{
    paddingLeft: "40px",
  }}
>
            <summary
  style={{
    fontSize: "16px",
    padding: "4px 0",
    cursor: "pointer",
  }}
>
  🏷 {underkategori}
</summary>

            {produkter
  .sort((a, b) => {
    if (!a.datum) return 1;
    if (!b.datum) return -1;

    return (
      new Date(a.datum) -
      new Date(b.datum)
    );
  })
  .map(
    (produkt) => (
                <div
                  key={
                    produkt.id
                  }
                  style={{
                    marginLeft: "20px",
                    padding:
                      "12px",
                    marginBottom:
                      "10px",
                    borderRadius:
                      "10px",
                    backgroundColor:
                      hämtaFärg(
                        produkt.datum
                      ),
                  }}
                >
                  <strong>
                    {produkt.namn}
                  </strong>

                  <div>
                    📍{" "}
                    {
                      produkt.plats
                    }
                  </div>

                  <div>
                    📅{" "}
                    {produkt.datum ||
                      "Saknas"}
                  </div>

                  <button
                    onClick={() => {
                      setRedigerarIndex(
                        produkt.id
                      );

                      setNyProdukt(
                        produkt.namn ||
                          ""
                      );

                      setNyKategori(
                        produkt.kategori ||
                          ""
                      );

                      setNyUnderkategori(
                        produkt.underkategori ||
                          ""
                      );

                      setNyPlats(
                        produkt.plats ||
                          "Höger skåp - Hylla 1"
                      );

                      setNyttDatum(
                        produkt.datum ||
                          ""
                      );
                    }}
                  >
                    ✏️ Redigera
                  </button>

                  <button
                    onClick={() =>
                      taBortProdukt(
                        produkt.id
                      )
                    }
                  >
                    🗑 Ta bort
                  </button>
                </div>
              )
            )}
          </details>
        )
      )}
    </details>
  )
)}
<hr />
<h2>
📍 Lagerplatser ({
  Object.keys(platser).length
})
</h2>

{Object.keys(platser).map(
  (plats) => (
    <details key={plats}>
      <summary>
        {plats} (
        {platser[plats].length}
        )
      </summary>

      {platser[plats].map(
        (produkt, index) => (
          <div
            key={index}
            style={{
              padding: "6px",
            }}
          >
            {produkt.namn}
          </div>
        )
      )}
    </details>
  )
)}
<div
  style={{
    marginTop: "60px",
    paddingTop: "20px",
    borderTop: "1px solid #ddd",
  }}
>
  <h3>
    📥 Import från Excel
  </h3>

  <input
    type="file"
    accept=".xlsx,.xls"
    onChange={importeraExcel}
  />

  <div>
    Importerade rader:
    {excelData.length}
  </div>
</div>
    </div>
  );
  
}

export default App;