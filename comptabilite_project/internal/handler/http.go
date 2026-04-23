
package handler

import (
    "net/http"
    "github.com/gin-gonic/gin"
    "comptabilite/internal/model"
    "comptabilite/internal/service"
)

func RegisterRoutes(r *gin.Engine) {
    r.POST("/clients", createClient)
    r.POST("/products", createProduct)
    r.POST("/invoices", createInvoice)
}

func createClient(c *gin.Context) {
    var cl model.Client
    c.BindJSON(&cl)
    service.Clients = append(service.Clients, cl)
    c.JSON(http.StatusCreated, cl)
}

func createProduct(c *gin.Context) {
    var p model.Product
    c.BindJSON(&p)
    service.Products = append(service.Products, p)
    c.JSON(http.StatusCreated, p)
}

func createInvoice(c *gin.Context) {
    var inv model.Invoice
    c.BindJSON(&inv)
    service.Invoices = append(service.Invoices, inv)
    c.JSON(http.StatusCreated, inv)
}
