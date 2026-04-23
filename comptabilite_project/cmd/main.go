
package main

import "github.com/gin-gonic/gin"
import "comptabilite/internal/handler"

func main() {
    r := gin.Default()
    handler.RegisterRoutes(r)
    r.Run(":8080")
}
