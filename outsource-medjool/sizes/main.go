package main

import (
	"bytes"
	_ "embed"
	"errors"
	"fmt"
	"log"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

var out *excelize.File

func replaceOutput(tmpName string) error {
	if err := os.Rename(tmpName, outputFileName); err == nil {
		return nil
	}

	// Windows does not overwrite an existing file with os.Rename.
	if err := os.Remove(outputFileName); err != nil && !errors.Is(err, os.ErrNotExist) {
		return err
	}
	return os.Rename(tmpName, outputFileName)
}

const outputFileName = "output.xlsx"

var (
	dateRE = regexp.MustCompile(`(\d{1,2})[-_](\d{1,2})(?:[-_](\d{2,4}))?`)
	osRE   = regexp.MustCompile(`(?i)os\s*(\d{1,2})\b`)
)

type supplier struct {
	Name string
	City string
}

var supplierCodes map[string]supplier

//go:embed output-template.xlsx
var templateXLSX []byte

func appendErrorLog(err error) {
	f, openErr := os.OpenFile("error.txt", os.O_APPEND|os.O_CREATE|os.O_WRONLY, 0o644)
	if openErr != nil {
		return
	}
	defer f.Close()

	fmt.Fprintf(f, "%s %v\n", time.Now().Format("2006-01-02 15:04:05"), err)
}

func loadSuppliers() error {

	rows, err := out.GetRows("اكواد الموردين")
	if err != nil {
		return err
	}

	supplierCodes = make(map[string]supplier, len(rows))
	for _, row := range rows[1:] {
		if len(row) < 3 {
			continue
		}
		code := strings.TrimSpace(row[0])
		if code == "" {
			continue
		}
		supplierCodes[code] = supplier{
			Name: strings.TrimSpace(row[1]),
			City: strings.TrimSpace(row[2]),
		}
	}
	return nil
}

func main() {
	err := run()

	if err != nil {
		log.Print(err)
		appendErrorLog(err)
		os.Exit(1)
	}
}

func isInputFile(name string) bool {
	if !strings.EqualFold(filepath.Ext(name), ".xlsx") {
		return false
	}
	return dateRE.MatchString(name)
}

var (
	lastInputIndex  = 2
	lastOutputIndex = 2
)

func ExtractOSCode(s string) string {
	match := osRE.FindStringSubmatch(s)

	if match == nil {
		return ""
	}

	return "os" + strings.ToLower(match[1])
}

func processFile(path string) error {
	f, err := excelize.OpenFile(path)
	if err != nil {
		return fmt.Errorf("can not open file %s: %w", path, err)
	}
	defer f.Close()

	for _, sheet := range f.GetSheetList() {
		if code := ExtractOSCode(sheet); code != "" {
			if err := handelSheet(f, sheet, code); err != nil {
				return err
			}
		}
	}
	return nil
}

func run() (err error) {

	out, err = excelize.OpenReader(bytes.NewReader(templateXLSX))
	if err != nil {
		return err
	}
	defer func() {
		if out != nil {
			out.Close()
		}
	}()

	if err := loadSuppliers(); err != nil {
		return err
	}

	InputDataDir, ok := os.LookupEnv("INPUT_DATA_DIR")
	if !ok {
		InputDataDir = "./"
	}

	entries, err := os.ReadDir(InputDataDir)
	if err != nil {
		return err
	}

	for _, e := range entries {
		name := e.Name()
		if e.IsDir() {
			continue
		}
		if strings.Contains(name, "Zone.Identifier") { // NOTE - ignore the shitty files Microslop creates
			continue
		}

		if isInputFile(name) {
			if err := processFile(path.Join(InputDataDir, name)); err != nil {
				return err
			}
		}
	}

	if lastInputIndex == 2 && lastOutputIndex == 2 {
		return fmt.Errorf("no data rows were written; %s was not updated", outputFileName)
	}

	// Excelize does not update the worksheet <dimension> when rows are duplicated,
	// so SheetJS (used by the website) reads only the template's first data row.
	if err := out.SetSheetDimension("input", fmt.Sprintf("A1:H%d", lastInputIndex-1)); err != nil {
		return err
	}
	if err := out.SetSheetDimension("output", fmt.Sprintf("A1:F%d", lastOutputIndex-1)); err != nil {
		return err
	}

	tmpName := "output.tmp.xlsx"
	if err := out.SaveAs(tmpName); err != nil {
		return err
	}
	if err := out.Close(); err != nil {
		return err
	}
	out = nil

	return replaceOutput(tmpName)

}

func ExtractDateFromFilename(filename string) (string, error) {
	match := dateRE.FindStringSubmatch(filepath.Base(filename))
	if match == nil {
		return "", fmt.Errorf("no date found in filename: %s", filename)
	}

	day, month, year := match[1], match[2], match[3]
	var (
		t   time.Time
		err error
	)

	switch len(year) {
	case 0:
		t, err = time.Parse("2-1", day+"-"+month)
		if err == nil {
			t = t.AddDate(time.Now().Year()-t.Year(), 0, 0)
		}
	case 2:
		t, err = time.Parse("2-1-06", day+"-"+month+"-"+year)
	case 4:
		t, err = time.Parse("2-1-2006", day+"-"+month+"-"+year)
	default:
		return "", fmt.Errorf("unsupported year %q in filename: %s", year, filename)
	}
	if err != nil {
		return "", err
	}

	return t.Format("02/01/2006"), nil
}

type grade int

const (
	unsetGrade grade = iota
	grade1
	grade2
	grade3
	grade4
	grade4Dust
	goldenCrown
	dry
	rutab
	underProcessing
	productionWaste
	waste
	compostWaste
	hashaf

	gradesCount
)

func (g grade) String() string {
	switch g {
	case unsetGrade:
		return "Unset Grade"
	case grade1:
		return "Grade 1"
	case grade2:
		return "Grade 2"
	case grade3:
		return "Grade 3"
	case grade4:
		return "Grade 4"
	case grade4Dust:
		return "Grade 4 (Dust Remains)"
	case goldenCrown:
		return "Golden Crown"
	case dry:
		return "Dry"
	case rutab:
		return "Rutab"
	case underProcessing:
		return "Under Processing"
	case productionWaste:
		return "Production Waste"
	case waste:
		return "Waste"
	case compostWaste:
		return "Compost Waste"
	case hashaf:
		return "Hashaf"
	default:
		return fmt.Sprintf("Unknown Grade: %d", g)
	}
}

type size int

const (
	unsetSize size = iota
	SuperJumbo
	Jumbo
	Large
	Medium
	Small
	UnderSize

	sizesCount
)

func (s size) String() string {
	switch s {
	case unsetSize:
		return "Unset Size"
	case SuperJumbo:
		return "Super Jumbo"
	case Jumbo:
		return "Jumbo"
	case Large:
		return "Large"
	case Medium:
		return "Medium"
	case Small:
		return "Small"
	case UnderSize:
		return "Under Size"
	default:
		return fmt.Sprintf("Unknown Size: %d", s)
	}
}

type color string

const (
	Dark  color = "Dark"
	Light color = "Light"
	Non   color = "Unset Color"
)

type sizedGrade struct {
	grade
	color
	size
}

func handelSheet(file *excelize.File, sheet, code string) error {
	const (
		rowWidth = 13
		startRow = 4
	)

	date, err := ExtractDateFromFilename(file.Path)
	if err != nil {
		return err
	}

	if _, ok := supplierCodes[code]; !ok {
		return fmt.Errorf("unknown supplier code %q for date %s", code, date)
	}

	grades := [gradesCount]float64{}
	sizesGradesDark := [gradesCount][sizesCount]float64{}
	sizesGradesLight := [gradesCount][sizesCount]float64{}
	sizesGradesNone := [gradesCount][sizesCount]float64{}

	rows, err := file.GetRows(sheet)
	if err != nil {
		return err
	}

	for _, row := range rows[startRow:] {
		for len(row) < rowWidth {
			row = append(row, "")
		}

		if v, err := strconv.ParseFloat(strings.TrimSpace(row[0]), 64); err == nil && v == 0 {
			break
		}

		row[1] = strings.ReplaceAll(strings.TrimSpace(row[1]), " ", "")
		if row[1] == "" {
			row[1] = code
		}

		row[7] = strings.ReplaceAll(strings.TrimSpace(row[7]), " ", "")
		if row[7] == "" {
			row[7] = code
		}

		gq, err := strconv.ParseFloat(row[3], 64)
		if err != nil {
			return fmt.Errorf("quantity \"%s\", is not a number", row[3])
		}

		if row[1] != "" && gq != 0 {
			if code != row[1] {
				return fmt.Errorf("conflict codes `%s` and `%s`", code, row[1])
			}

			gradeText := strings.Join(strings.Fields(row[6]), " ")
			if gradeText == "" {
				return fmt.Errorf("missing grade for date %s code %s quantity %q", date, code, row[6])
			}

			grade := unsetGrade
			switch gradeText {
			case "مطوق":
				grade = goldenCrown
			case "1":
				grade = grade1
			case "2":
				grade = grade2
			case "3":
				grade = grade3
			case "4":
				grade = grade4
			case "4 بقايا اتربه", "بقايا اتربه":
				grade = grade4Dust
			case "مرطب":
				grade = rutab
			case "هالك":
				grade = waste
			case "جاف":
				grade = dry
			case "تحت التصنيع":
				grade = underProcessing
			case "هالك تصنيع", "Production Waste", "production waste", "PRODUCTION WASTE":
				grade = productionWaste
			case "هالك كمبوست", "Compost Waste", "compost waste", "COMPOST WASTE":
				grade = compostWaste
			case "حشف", "Hashaf", "hashaf", "HASHAF":
				grade = hashaf
			default:
				return fmt.Errorf("grade `%s` is unknown", gradeText)
			}

			grades[grade] += gq

		}

		q, err := strconv.ParseFloat(row[9], 64)
		if err != nil {
			return fmt.Errorf("quantity \"%s\", is not a number", row[9])
		}

		if row[7] != "" && q != 0 {
			if code != row[7] {
				return fmt.Errorf("conflict codes `%s` and `%s`", code, row[7])
			}

			Text := strings.Join(strings.Fields(row[12]), " ")
			if Text == "" {
				return fmt.Errorf("missing grade for date %s code %s quantity %q", date, code, row[12])
			}

			switch strings.TrimSpace(Text) {
			case "L.D.A":
				sizesGradesDark[grade1][Large] += q
			case "S.L.A":
				sizesGradesLight[grade1][Large] += q
			case "اندر سايز A":
				sizesGradesNone[grade1][UnderSize] += q
			case "M.D.A":
				sizesGradesDark[grade1][Medium] += q
			case "S.D.A":
				sizesGradesDark[grade1][Small] += q
			case "M.L.A":
				sizesGradesLight[grade1][Medium] += q
			case "J.D.A":
				sizesGradesDark[grade1][Jumbo] += q
			case "S.J.A":
				sizesGradesDark[grade1][SuperJumbo] += q
			case "L.L.A":
				sizesGradesLight[grade1][Large] += q
			case "L.D.B":
				sizesGradesDark[grade2][Large] += q
			case "S.L.B":
				sizesGradesLight[grade2][Large] += q
			case "S.D.B":
				sizesGradesDark[grade2][Small] += q
			case "M.D.B":
				sizesGradesDark[grade2][Medium] += q
			case "J.D.B":
				sizesGradesDark[grade2][Jumbo] += q
			case "S.J.D.B":
				sizesGradesDark[grade2][SuperJumbo] += q
			case "اندر سايز B":
				sizesGradesNone[grade2][UnderSize] += q
			case "M.L.B":
				sizesGradesLight[grade2][Medium] += q
			case "L.L.B":
				sizesGradesLight[grade2][Large] += q
			case "تحت التصنيع":
				sizesGradesNone[underProcessing][unsetSize] += q
			case "هالك":
				sizesGradesNone[unsetGrade][unsetSize] += q
			case "J.B":
				sizesGradesNone[grade2][Jumbo] += q
			case "S.J.B":
				sizesGradesNone[grade2][SuperJumbo] += q

			default:
				return fmt.Errorf("unknown sized grade %s", Text)
			}

		}

	}

	for g, quantity := range grades {
		if err := AddInput(date, code, grade(g), quantity); err != nil {
			return err
		}
	}

	for g, sizes := range sizesGradesDark {
		for s, quantity := range sizes {
			sg := sizedGrade{
				grade: grade(g),
				color: Dark,
				size:  size(s),
			}

			if err := AddOutput(date, code, sg, quantity); err != nil {
				return err
			}
		}
	}

	for g, sizes := range sizesGradesLight {
		for s, quantity := range sizes {
			sg := sizedGrade{
				grade: grade(g),
				color: Light,
				size:  size(s),
			}

			if err := AddOutput(date, code, sg, quantity); err != nil {
				return err
			}
		}
	}

	for g, sizes := range sizesGradesNone {
		for s, quantity := range sizes {
			sg := sizedGrade{
				grade: grade(g),
				color: Non,
				size:  size(s),
			}

			if err := AddOutput(date, code, sg, quantity); err != nil {
				return err
			}
		}
	}

	return nil
}

func AddInput(date, code string, grade grade, quantity float64) error {
	if quantity == 0 {
		return nil
	}

	const (
		sheet = "input"
	)

	if err := out.DuplicateRow(sheet, lastInputIndex); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("A%d", lastInputIndex), date); err != nil {
		return err
	}
	if err := out.SetCellStr(sheet, fmt.Sprintf("B%d", lastInputIndex), code); err != nil {
		return err
	}
	if err := out.SetCellFloat(sheet, fmt.Sprintf("C%d", lastInputIndex), quantity, 2, 64); err != nil {
		return err
	}

	if err := out.SetCellValue(sheet, fmt.Sprintf("D%d", lastInputIndex), grade); err != nil {
		return err
	}

	info := supplierCodes[code]
	if err := out.SetCellStr(sheet, fmt.Sprintf("E%d", lastInputIndex), info.Name); err != nil {
		return err
	}
	if err := out.SetCellStr(sheet, fmt.Sprintf("F%d", lastInputIndex), info.City); err != nil {
		return err
	}

	lastInputIndex++
	return nil
}

func AddOutput(date, code string, sg sizedGrade, quantity float64) error {
	if quantity == 0 {
		return nil
	}

	const (
		sheet = "output"
	)

	if err := out.DuplicateRow(sheet, lastOutputIndex); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("A%d", lastOutputIndex), date); err != nil {
		return err
	}
	if err := out.SetCellStr(sheet, fmt.Sprintf("B%d", lastOutputIndex), code); err != nil {
		return err
	}
	if err := out.SetCellFloat(sheet, fmt.Sprintf("C%d", lastOutputIndex), quantity, 2, 64); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("d%d", lastOutputIndex), sg.size.String()); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("e%d", lastOutputIndex), string(sg.color)); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("f%d", lastOutputIndex), sg.grade.String()); err != nil {
		return err
	}

	info := supplierCodes[code]

	if err := out.SetCellStr(sheet, fmt.Sprintf("g%d", lastOutputIndex), info.Name); err != nil {
		return err
	}

	if err := out.SetCellStr(sheet, fmt.Sprintf("h%d", lastOutputIndex), info.City); err != nil {
		return err
	}

	lastOutputIndex++
	return nil
}
