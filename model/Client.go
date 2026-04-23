package model

type Client struct {
	ID uint64

	Name  string `json:"name"`
	Email string `json:"email"`
}
