package main

import (
	"errors"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/xuri/excelize/v2"
)

func Today() string {
	return time.Now().Format("20060102")
}

func openExcelFile(pathArg string) *excelize.File {
	_, err := os.Stat(pathArg)
	if err != nil {
		if errors.Is(err, os.ErrNotExist) {
			fmt.Printf("No such file: %s\n", pathArg)
			os.Exit(1)
		} else {
			fmt.Printf("%s\n", err)
		}
	}
	if filepath.Ext(pathArg) != ".xlsx" {
		fmt.Printf("Files must be Excel .xlsx files!\n")
		os.Exit(1)
	}

	wb, err := excelize.OpenFile(pathArg)
	if err != nil {
		fmt.Printf("Error opening: %s\n", pathArg)
		fmt.Printf("%s\n", err)
		os.Exit(1)
	}

	return wb
}

type WorkSheetVars struct {
	WorkSheet          string
	DepartmentRow      int
	DepartmentColumn   int
	ItemNumberRow      int
	HeaderRow          int
	OrderRowsStart     int
	OrderRowsEnd       int
	DetailColumnStart  int
	DetailColumnEnd    int
	DetailRowStart     int
	DetailRowEnd       int
	AccountColumnStart int
	AccountColumnEnd   int
}

func CellName(column, row int) string {
	cellName, _ := excelize.CoordinatesToCellName(column+1, row+1)
	return cellName
}

var (
	digitCheck         = regexp.MustCompile(`^[0-9]+$`)
	accountNumberCheck = regexp.MustCompile(`^[0-9]{8}$`)
)

func checkForDepartment(column, row int, value string, vars *WorkSheetVars) {
	value = strings.Trim(value, "\r\n ")
	if strings.Contains(value, "Department") && vars.DepartmentRow == 0 {
		vars.DepartmentRow = row
		vars.DepartmentColumn = column + 1
	} else if strings.Contains(value, "Item #") && vars.ItemNumberRow == 0 {
		vars.ItemNumberRow = row
		if vars.DetailColumnStart == 0 {
			vars.DetailColumnStart = column + 1
		}
		vars.DetailColumnEnd = column
	} else if value == "Order" && vars.HeaderRow == 0 {
		vars.HeaderRow = row
		vars.OrderRowsStart = row + 1
	}
	if row == vars.ItemNumberRow && digitCheck.MatchString(value) {
		if column > vars.DetailColumnEnd {
			vars.DetailColumnEnd = column
		}
	}
	if row >= vars.OrderRowsStart && accountNumberCheck.MatchString(value) {
		vars.AccountColumnEnd = column
		vars.OrderRowsEnd = row
	}
}

type OrderDetail struct {
	ItemCode string
	OrderQty string
}

type OrderHeader struct {
	Cmpn     string
	Divn     string
	Dptn     string
	Whsn     string
	Account  string
	SalesRep string
	ShipDate string
	MemoCode string
	Details  []OrderDetail
}

func (o OrderHeader) ToString() string {
	if len(o.Details) == 0 {
		return ""
	}
	sb := strings.Builder{}
	for _, detail := range o.Details {

		sb.WriteString(fmt.Sprintf("%3s", "")) // RCDCD and RMTSRC
		sb.WriteString(fmt.Sprintf("%3s", o.Cmpn))
		sb.WriteString(fmt.Sprintf("%3s", o.Divn))
		sb.WriteString(fmt.Sprintf("%3s", o.Dptn))
		sb.WriteString(fmt.Sprintf("%3s", o.Whsn))
		sb.WriteString(fmt.Sprintf("%10s", o.Account))
		sb.WriteString(fmt.Sprintf("%3s", o.SalesRep))
		sb.WriteString(fmt.Sprintf("%-2s", o.MemoCode))
		sb.WriteString(fmt.Sprintf("%8s", o.ShipDate))
		sb.WriteString(fmt.Sprintf("%10s", detail.ItemCode))
		sb.WriteString(fmt.Sprintf("%4s", detail.OrderQty))
		sb.WriteString(fmt.Sprintf("%9s", ""))  // PRICE
		sb.WriteString(fmt.Sprintf("%9s", ""))  // COST
		sb.WriteString(fmt.Sprintf("%1s", ""))  // BCCD
		sb.WriteString(fmt.Sprintf("%20s", "")) // PONO
		sb.WriteString("\r\n")
	}
	return sb.String()
}

func NewOrder(account string) OrderHeader {
	return OrderHeader{
		Cmpn:     "1",
		Divn:     "1",
		Dptn:     "1",
		Account:  strings.Trim(account, " "),
		ShipDate: Today(),
		MemoCode: "PO",
		Details:  []OrderDetail{},
	}
}

func parseOrders(wb *excelize.File, vars *WorkSheetVars) []OrderHeader {
	orders := []OrderHeader{}

	for orderIndex := range vars.OrderRowsEnd - vars.OrderRowsStart {
		orderRow := orderIndex + vars.OrderRowsStart
		// TODO: need to choose proper account column - not just the first
		accountNo, _ := wb.GetCellValue(vars.WorkSheet, CellName(vars.AccountColumnStart, orderRow))
		// fmt.Printf("Account: %s\n", accountNo)

		order := NewOrder(accountNo)

		for orderColumnIndex := range vars.DetailColumnEnd - vars.DetailColumnStart {
			orderColumn := orderColumnIndex + vars.DetailColumnStart
			itemNo, _ := wb.GetCellValue(vars.WorkSheet, CellName(orderColumn, vars.ItemNumberRow))
			orderQty, _ := wb.GetCellValue(vars.WorkSheet, CellName(orderColumn, orderRow))
			if digitCheck.MatchString(orderQty) {

				qty, err := strconv.Atoi(orderQty)
				if err != nil {
					continue
				}
				if qty <= 0 {
					continue
				}

				detail := OrderDetail{
					ItemCode: itemNo,
					OrderQty: fmt.Sprintf("%d", qty),
				}
				order.Details = append(order.Details, detail)
			}
		}

		if len(order.Details) > 0 {
			orders = append(orders, order)
		}
	}

	return orders
}

func writeOrders(orders []OrderHeader) {
	for _, order := range orders {
		fmt.Println(order.ToString())
	}
}

type StoreId struct {
	StoreNo      string
	DepartmentNo string
	AccountCode  string
}

const STORES_SHEET = "STORES"

func loadStoreIds(wb *excelize.File) []StoreId {
	storeIds := []StoreId{}
	consecutiveBlanks := 0
	for x := range 100000 {
		storeNo, _ := wb.GetCellValue(STORES_SHEET, CellName(0, x))
		deptNo, _ := wb.GetCellValue(STORES_SHEET, CellName(1, x))
		acctCode, _ := wb.GetCellValue(STORES_SHEET, CellName(2, x))
		acctCode = strings.Trim(acctCode, " ")

		// fmt.Printf("%s %s %s\n", storeNo, deptNo, acctCode)

		if consecutiveBlanks > 100 {
			break
		}

		if !digitCheck.MatchString(storeNo) {
			consecutiveBlanks += 1
			continue
		}
		if !digitCheck.MatchString(deptNo) {
			consecutiveBlanks += 1
			continue
		}
		if !accountNumberCheck.MatchString(acctCode) {
			consecutiveBlanks += 1
			continue
		}

		storeIds = append(storeIds, StoreId{
			StoreNo:      storeNo,
			DepartmentNo: deptNo,
			AccountCode:  acctCode,
		})

	}
	return storeIds
}

func parseExcelFile(wb *excelize.File) []OrderHeader {
	defer func() {
		wb.Close()
	}()

	orders := []OrderHeader{}

	for _, sheet := range wb.GetSheetList() {

		vars := &WorkSheetVars{WorkSheet: sheet}

		for rowIndex := range 1000 {
			for columnIndex := range 100 {
				cellValue, _ := wb.GetCellValue(sheet, CellName(columnIndex, rowIndex))
				checkForDepartment(columnIndex, rowIndex, cellValue, vars)
			}
		}

		if vars.DepartmentRow == 0 {
			continue
		}

		fmt.Printf("Sheet:           %s\n", vars.WorkSheet)
		fmt.Printf("Dpt Row:         %d\n", vars.DepartmentRow)
		fmt.Printf("Item Num Row:    %d\n", vars.ItemNumberRow)
		fmt.Printf("Header Row:      %d\n", vars.HeaderRow)
		fmt.Printf("Dpt Column:      %d\n", vars.DepartmentColumn)
		fmt.Printf("Dtl Col End:     %d\n", vars.DetailColumnStart)
		fmt.Printf("Dtl Col End:     %d\n", vars.DetailColumnEnd)
		fmt.Printf("Dtl Row Start:   %d\n", vars.OrderRowsStart)
		fmt.Printf("Dtl Row End:     %d\n", vars.OrderRowsEnd)
		fmt.Printf("Acct Col Start:  %d\n", vars.AccountColumnStart)
		fmt.Printf("Acct Col End:    %d\n", vars.AccountColumnEnd)

		orders = append(orders, parseOrders(wb, vars)...)

	}

	return orders
}

func validateAllDigits(values ...string) bool {
	for _, v := range values {
		if !digitCheck.MatchString(v) {
			return false
		}
	}
	return true
}

func lookupAccountCode(stores []StoreId, storeId, deptId string) (string, error) {
	for _, store := range stores {
		if store.StoreNo == storeId && store.DepartmentNo == deptId {
			return store.AccountCode, nil
		}
	}
	return "", fmt.Errorf("no such account for %s %s", storeId, deptId)
}

func parseExcelFile2(wb *excelize.File) []OrderHeader {
	defer func() {
		wb.Close()
	}()

	orders := []OrderHeader{}

	_, err := wb.GetSheetIndex(STORES_SHEET)
	if err != nil {
		fmt.Println("Spreadsheet does not contain a STORES sheet. Skipping excel parsing.")
		return orders
	}
	storeIds := loadStoreIds(wb)

	fmt.Printf("%d store accounts loaded...\n", len(storeIds))

	sheet := wb.GetSheetName(0)
	consecutiveBlanks := 0

	for x := range 100000 {
		if consecutiveBlanks > 10000 {
			break
		}
		storeNo, _ := wb.GetCellValue(sheet, CellName(3, x))
		deptNo, _ := wb.GetCellValue(sheet, CellName(4, x))
		itemNo, _ := wb.GetCellValue(sheet, CellName(5, x))
		ordQty, _ := wb.GetCellValue(sheet, CellName(6, x))
		if !validateAllDigits(storeNo, deptNo, itemNo, ordQty) {
			consecutiveBlanks += 1
			continue
		}
		accountCode, err := lookupAccountCode(storeIds, storeNo, deptNo)
		if err != nil {
			consecutiveBlanks += 1
			fmt.Printf("ERROR: %s\n", err)
			continue
		}

		order := NewOrder(accountCode)
		order.Details = append(order.Details, OrderDetail{
			ItemCode: itemNo,
			OrderQty: ordQty,
		})

		orders = append(orders, order)

	}

	return orders
}

type OrderWriter struct {
	Orders   []OrderHeader
	SrcPaths []string
}

func (ow *OrderWriter) AddSrc(src string) {
	ow.SrcPaths = append(ow.SrcPaths, src)
}

func (ow *OrderWriter) AddOrders(orders ...OrderHeader) {
	ow.Orders = append(ow.Orders, orders...)
}

func (ow *OrderWriter) Filename() string {
	return fmt.Sprintf("order-loader-%s.txt", time.Now().Format("2006-01-02-150405"))
}

func (ow *OrderWriter) Write() {
	sb := strings.Builder{}
	for _, order := range ow.Orders {
		sb.WriteString(order.ToString())
	}
	fmt.Print(sb.String())
	os.WriteFile(ow.Filename(), []byte(sb.String()), os.FileMode(0777))
}

func NewOrderWriter() *OrderWriter {
	return &OrderWriter{
		Orders:   []OrderHeader{},
		SrcPaths: []string{},
	}
}

func main() {
	fmt.Print("Hola....\n")
	fmt.Printf("%v\n", os.Args)

	if len(os.Args) == 1 {
		fmt.Println("No files provided!")
		os.Exit(0)
	}

	writer := NewOrderWriter()

	for index, arg := range os.Args[1:] {
		fmt.Printf("%d - %s\n", index, arg)
		wb := openExcelFile(arg)
		fmt.Printf("%s\n", wb.Path)
		writer.AddSrc(wb.Path)

		// try parsing standard format
		orders := parseExcelFile(wb)
		if len(orders) > 0 {
			writer.AddOrders(orders...)
			writer.Write()
			continue
		}
		// try parsing sprouts format
		orders = parseExcelFile2(wb)
		if len(orders) > 0 {
			writer.AddOrders(orders...)
			writer.Write()
			continue
		}

		fmt.Println("There are no orders in this file!")
	}

	fmt.Println("All files processed.")
}
