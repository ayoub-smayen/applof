package main

import (
	"crypto/sha256"
	"encoding/hex"
	"time"
)

type Block struct {
	Index        int64
	Timestamp    int64
	Data         string
	PreviousHash string
	Hash         string
	Nonce        int
}

type Blockchain struct {
	blk []*Block
}

func (b *Block) CalculateHash() string {
	record := string(b.Index) + string(b.Timestamp) + b.Data + string(b.Nonce)
	h := sha256.New()
	h.Write([]byte(record))
	hashed := h.Sum(nil)

	return hex.EncodeToString(hashed)
}

func createGenesisBlock() *Block {
	return &Block{0, time.Now().Unix(), "Geneisis block", "0", "", 0}

}

func NewBlockchain() *Blockchain {
	blockchain := &Blockchain{}
	blockchain.blk = append(blockchain.blk, createGenesisBlock())
	return blockchain

}
