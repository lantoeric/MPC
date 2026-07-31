package main

import (
	"archive/zip"
	"bytes"
	"embed"
	"encoding/json"
	"encoding/xml"
	"fmt"
		"net/http"
	"os"
	"os/exec"
	"runtime"
	"strconv"
	"strings"
	"time"
)

//go:embed index.html
var content embed.FS

type Line struct {
	Kind    string  `json:"kind"`
	Desc    string  `json:"desc"`
	Note    string  `json:"note"`
	QtyText string  `json:"qtyText"`
	QtyNum  float64 `json:"qtyNum"`
	DayMode string  `json:"dayMode"`
	Unit    float64 `json:"unit"`
	Total   float64 `json:"total"`
}

type XlsxRequest struct {
	Ref, Client, Contact, Address, Phone, Email, Event, Place, Dates, Title, Notes string
	Days                                                                           int    `json:"days"`
	Partner                                                                        bool   `json:"partner"`
	Lines                                                                          []Line `json:"lines"`
}

func openBrowser(url string) {
	var cmd *exec.Cmd
	switch runtime.GOOS {
	case "windows":
		cmd = exec.Command("rundll32", "url.dll,FileProtocolHandler", url)
	case "darwin":
		cmd = exec.Command("open", url)
	default:
		cmd = exec.Command("xdg-open", url)
	}
	_ = cmd.Start()
}
func esc(s string) string { var b bytes.Buffer; _ = xml.EscapeText(&b, []byte(s)); return b.String() }
func inlineCell(ref, value string, style int) string {
	return fmt.Sprintf(`<c r="%s" t="inlineStr" s="%d"><is><t xml:space="preserve">%s</t></is></c>`, ref, style, esc(value))
}
func numCell(ref string, v float64, style int) string {
	return fmt.Sprintf(`<c r="%s" s="%d"><v>%s</v></c>`, ref, style, strconv.FormatFloat(v, 'f', -1, 64))
}
func formulaCell(ref, f string, cached float64, style int) string {
	return fmt.Sprintf(`<c r="%s" s="%d"><f>%s</f><v>%s</v></c>`, ref, style, esc(f), strconv.FormatFloat(cached, 'f', -1, 64))
}
func rowXML(r int, h float64, cells ...string) string {
	ht := ""
	if h > 0 {
		ht = fmt.Sprintf(` ht="%.1f" customHeight="1"`, h)
	}
	return fmt.Sprintf(`<row r="%d"%s>%s</row>`, r, ht, strings.Join(cells, ""))
}

func buildXlsx(req XlsxRequest) ([]byte, error) {
	if req.Days < 1 {
		req.Days = 1
	}
	var sh strings.Builder
	sh.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0"><pane ySplit="12" topLeftCell="A13" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18"/><cols><col min="1" max="1" width="25" customWidth="1"/><col min="2" max="2" width="37" customWidth="1"/><col min="3" max="3" width="10" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/><col min="5" max="5" width="18" customWidth="1"/><col min="6" max="6" width="19" customWidth="1"/></cols><sheetData>`)

	// En-tête professionnel et lisible sur toute la largeur.
	sh.WriteString(rowXML(1, 30, inlineCell("A1", "MULTIMEDIA PRAISE CENTER SARL", 1), inlineCell("E1", "FACTURE PROFORMA", 2)))
	sh.WriteString(rowXML(2, 20, inlineCell("A2", "Lot II C 24 Ampandrana - Antananarivo 101 - Madagascar", 3), inlineCell("E2", "Référence", 6), inlineCell("F2", req.Ref, 14)))
	sh.WriteString(rowXML(3, 20, inlineCell("A3", "Tél. : 034 95 530 59 | Email : lantompc@gmail.com", 3), inlineCell("E3", "Émise le", 6), inlineCell("F3", time.Now().Format("02/01/2006"), 14)))
	sh.WriteString(rowXML(4, 20, inlineCell("A4", "NIF : 5003 289 288 - STAT : 74908 11 2019 0 01314 - RCS/CIN : 101 211 115 592", 3), inlineCell("E4", "Validité", 6), inlineCell("F4", "15 jours", 14)))
	sh.WriteString(rowXML(5, 44, inlineCell("A5", req.Title, 5)))

	// Informations client : chaque valeur reste modifiable.
	sh.WriteString(rowXML(6, 24, inlineCell("A6", "Client", 6), inlineCell("B6", req.Client, 14), inlineCell("D6", "Contact", 6), inlineCell("E6", req.Contact, 14)))
	sh.WriteString(rowXML(7, 24, inlineCell("A7", "Adresse", 6), inlineCell("B7", req.Address, 14), inlineCell("D7", "Téléphone", 6), inlineCell("E7", req.Phone, 23)))
	sh.WriteString(rowXML(8, 24, inlineCell("A8", "Événement", 6), inlineCell("B8", req.Event, 14), inlineCell("D8", "E-mail", 6), inlineCell("E8", req.Email, 14)))
	sh.WriteString(rowXML(9, 24, inlineCell("A9", "Lieu", 6), inlineCell("B9", req.Place, 14), inlineCell("D9", "Jours facturés", 6), numCell("E9", float64(req.Days), 15)))
	sh.WriteString(rowXML(10, 24, inlineCell("A10", "Dates", 6), inlineCell("B10", req.Dates, 14), inlineCell("D10", "Remise (%)", 6), numCell("E10", map[bool]float64{true: 10, false: 0}[req.Partner], 24)))
	sh.WriteString(rowXML(11, 10))
	sh.WriteString(rowXML(12, 30, inlineCell("A12", "Désignation", 8), inlineCell("B12", "Détails / observations", 8), inlineCell("C12", "Quantité", 8), inlineCell("D12", "Jours", 8), inlineCell("E12", "Prix unitaire (Ar)", 8), inlineCell("F12", "Montant (Ar)", 8)))

	r := 13
	billRows := []int{}
	groupStart := 0
	mergeRefs := []string{"A1:D1", "E1:F1", "A2:D2", "A3:D3", "A4:D4", "A5:F5", "B6:C6", "E6:F6", "B7:C7", "E7:F7", "B8:C8", "E8:F8", "B9:C9", "E9:F9", "B10:C10", "E10:F10"}
	for _, l := range req.Lines {
		A, B, C, D, E, F := fmt.Sprintf("A%d", r), fmt.Sprintf("B%d", r), fmt.Sprintf("C%d", r), fmt.Sprintf("D%d", r), fmt.Sprintf("E%d", r), fmt.Sprintf("F%d", r)
		switch l.Kind {
		case "group":
			groupStart = r + 1
			text := l.Desc
			if l.Note != "" {
				text += " — " + l.Note
			}
			sh.WriteString(rowXML(r, 28, inlineCell(A, text, 9)))
			mergeRefs = append(mergeRefs, fmt.Sprintf("A%d:F%d", r, r))
		case "subtotal":
			formula := "0"
			if groupStart > 0 && r-1 >= groupStart {
				formula = fmt.Sprintf("SUM(F%d:F%d)", groupStart, r-1)
			}
			label := l.Desc
			if l.Note != "" {
				label += " — " + l.Note
			}
			sh.WriteString(rowXML(r, 26, inlineCell(A, label, 10), formulaCell(F, formula, l.Total, 11)))
			mergeRefs = append(mergeRefs, fmt.Sprintf("A%d:E%d", r, r))
			groupStart = 0
		default:
			q := l.QtyNum
			if q <= 0 {
				q = 1
			}
			daysFormula, cachedDays := "1", 1.0
			if l.DayMode != "fixed" && l.Unit != 0 {
				daysFormula, cachedDays = "$E$9", float64(req.Days)
			}
			styleA := 12
			if l.Kind == "detail" {
				styleA = 13
			}
			sh.WriteString(rowXML(r, 26,
				inlineCell(A, l.Desc, styleA), inlineCell(B, l.Note, 14), numCell(C, q, 15), formulaCell(D, daysFormula, cachedDays, 15), numCell(E, l.Unit, 16), formulaCell(F, fmt.Sprintf("C%d*D%d*E%d", r, r, r), l.Total, 25)))
			billRows = append(billRows, r)
		}
		r++
	}

	// Totaux avec valeurs mises en cache correctement pour un affichage immédiat.
	r++
	subRow := r
	refs := []string{}
	cachedSub := 0.0
	for _, rr := range billRows {
		refs = append(refs, fmt.Sprintf("F%d", rr))
	}
	for _, l := range req.Lines {
		if l.Kind != "group" && l.Kind != "subtotal" {
			cachedSub += l.Total
		}
	}
	sf := "0"
	if len(refs) > 0 {
		sf = "SUM(" + strings.Join(refs, ",") + ")"
	}
	sh.WriteString(rowXML(r, 26, inlineCell(fmt.Sprintf("D%d", r), "Sous-total", 17), formulaCell(fmt.Sprintf("F%d", r), sf, cachedSub, 18)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("D%d:E%d", r, r))
	r++
	discRow := r
	rate := 0.0
	if req.Partner {
		rate = 10
	}
	cachedDisc := -cachedSub * rate / 100
	sh.WriteString(rowXML(r, 26, inlineCell(fmt.Sprintf("D%d", r), "Remise", 17), formulaCell(fmt.Sprintf("F%d", r), fmt.Sprintf("-F%d*$E$10/100", subRow), cachedDisc, 18)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("D%d:E%d", r, r))
	r++
	cachedTotal := cachedSub + cachedDisc
	sh.WriteString(rowXML(r, 32, inlineCell(fmt.Sprintf("D%d", r), "TOTAL PROFORMA", 19), formulaCell(fmt.Sprintf("F%d", r), fmt.Sprintf("F%d+F%d", subRow, discRow), cachedTotal, 20)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("D%d:E%d", r, r))

	r += 2
	sh.WriteString(rowXML(r, 44, inlineCell(fmt.Sprintf("A%d", r), "Observations", 6), inlineCell(fmt.Sprintf("B%d", r), req.Notes, 14)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("B%d:F%d", r, r))
	r++
	sh.WriteString(rowXML(r, 46, inlineCell(fmt.Sprintf("A%d", r), "Cellules jaunes : informations et paramètres modifiables. Cellules bleues : formules préremplies, également modifiables si nécessaire. Les montants se recalculent automatiquement dans Excel.", 21)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("A%d:F%d", r, r))
	r++
	sh.WriteString(rowXML(r, 70, inlineCell(fmt.Sprintf("D%d", r), "La direction\nRandrianarimalala Lanto Eric\nSignature et tampon", 22)))
	mergeRefs = append(mergeRefs, fmt.Sprintf("D%d:F%d", r, r))

	sh.WriteString(`</sheetData>`)
	sh.WriteString(fmt.Sprintf(`<mergeCells count="%d">`, len(mergeRefs)))
	for _, m := range mergeRefs {
		sh.WriteString(`<mergeCell ref="` + m + `"/>`)
	}
	sh.WriteString(`</mergeCells>`)
	sh.WriteString(`<printOptions horizontalCentered="1"/><pageMargins left="0.25" right="0.25" top="0.35" bottom="0.35" header="0.15" footer="0.15"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1" paperSize="9"/><headerFooter><oddFooter>&amp;CPage &amp;P / &amp;N</oddFooter></headerFooter></worksheet>`)

	styles := `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="164" formatCode="# ##0 &quot;Ar&quot;"/><numFmt numFmtId="165" formatCode="0.00%"/></numFmts><fonts count="6"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="17"/><color rgb="FF0B1F3A"/><name val="Calibri"/></font><font><b/><sz val="15"/><color rgb="FF0B1F3A"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><i/><sz val="9"/><color rgb="FF667085"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FF0B1F3A"/><name val="Calibri"/></font></fonts><fills count="8"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF3B0"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEEF2F7"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0B1F3A"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE8F4"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF9E6"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEAF2FB"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFD7DEE8"/></left><right style="thin"><color rgb="FFD7DEE8"/></right><top style="thin"><color rgb="FFD7DEE8"/></top><bottom style="thin"><color rgb="FFD7DEE8"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="26">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment wrapText="1" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment horizontal="right"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0"><alignment vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment wrapText="1" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="5" fillId="2" borderId="1" xfId="0"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="1" fillId="7" borderId="1" xfId="0" applyNumberFormat="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment indent="1" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="2" borderId="1" xfId="0" applyNumberFormat="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="164" fontId="1" fillId="7" borderId="1" xfId="0" applyNumberFormat="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="164" fontId="3" fillId="4" borderId="0" xfId="0" applyNumberFormat="1"><alignment horizontal="right" vertical="center"/></xf>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0"><alignment wrapText="1" vertical="top"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0"><alignment horizontal="left" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="2" borderId="1" xfId="0"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1"><alignment horizontal="right" vertical="center"/></xf>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`

	files := map[string][]byte{
		"[Content_Types].xml":        []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`),
		"_rels/.rels":                []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`),
		"xl/workbook.xml":            []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="FACTURE PROFORMA" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>`),
		"xl/_rels/workbook.xml.rels": []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`),
		"xl/worksheets/sheet1.xml":   []byte(sh.String()),
		"xl/styles.xml":              []byte(styles),
		"docProps/core.xml":          []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>MULTIMEDIA PRAISE CENTER SARL</dc:creator><dc:title>Facture proforma MPC</dc:title></cp:coreProperties>`),
		"docProps/app.xml":           []byte(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>MPC Configurateur Client</Application></Properties>`),
	}
	buf := new(bytes.Buffer)
	zw := zip.NewWriter(buf)
	for name, data := range files {
		w, e := zw.Create(name)
		if e != nil {
			return nil, e
		}
		if _, e = w.Write(data); e != nil {
			return nil, e
		}
	}
	if e := zw.Close(); e != nil {
		return nil, e
	}
	return buf.Bytes(), nil
}

func main() {
	page, err := content.ReadFile("index.html")
	if err != nil {
		panic(err)
	}
	mux := http.NewServeMux()
	mux.HandleFunc("/", func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "text/html; charset=utf-8")
		fmt.Fprint(w, string(page))
	})
	mux.HandleFunc("/export-xlsx", func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodPost {
			http.Error(w, "Méthode non autorisée", 405)
			return
		}
		var req XlsxRequest
		r.Body = http.MaxBytesReader(w, r.Body, 10<<20)
		if e := json.NewDecoder(r.Body).Decode(&req); e != nil {
			http.Error(w, "Données invalides : "+e.Error(), 400)
			return
		}
		data, e := buildXlsx(req)
		if e != nil {
			http.Error(w, "Erreur de génération : "+e.Error(), 500)
			return
		}
		fn := strings.NewReplacer("/", "-", "\\", "-", ":", "-", "\"", "", "*", "", "?", "", "<", "", ">", "", "|", "").Replace(req.Ref + "_" + req.Client + ".xlsx")
		w.Header().Set("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
		w.Header().Set("Content-Disposition", `attachment; filename="`+fn+`"`)
		w.Header().Set("Content-Length", strconv.Itoa(len(data)))
		w.Header().Set("Cache-Control", "no-store")
		_, _ = w.Write(data)
	})
	port := os.Getenv("PORT")
	if port == "" {
		port = "8080"
		url := "http://127.0.0.1:" + port
		go func() { time.Sleep(500 * time.Millisecond); openBrowser(url) }()
	}
	addr := "0.0.0.0:" + port
	fmt.Println("MPC Configurateur disponible sur", addr)
	if e := http.ListenAndServe(addr, mux); e != nil {
		panic(e)
	}
}
