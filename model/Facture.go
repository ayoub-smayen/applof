package model

type InvoiceLine struct {
	ProductID uint64
	Quantity  int
	UnitPrice float64
}
type Invice struct {
	ID       uint64
	ClientID uint64
	Total    float64
	Lines    []InvoiceLine
}
